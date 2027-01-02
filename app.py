"""
PILOT-CABINET : outil de pilotage d'un cabinet d'ingénierie en bâtiment.

Modules : tableau de bord, CRM, devis, chantiers (planning), paiements, finance, marketing,
prévisions, reporting PDF/Excel, administration (utilisateurs, rôles, sauvegardes, journal),
fiche de suivi complète de chaque chantier (phases, jalons, journal, situations, ordres de service, avenants,
risques, photos datées, réception, prévision de fin), tableau de bord stratégique avec actions prioritaires,
et comptabilité de gestion : facturation (acompte / intermédiaire / solde, numérotation FA-AAAA-NNNN, PDF), trésorerie
(solde initial, entrées, sorties, prévision, besoin de financement), budgets (initial, révisé, engagements, reste à engager)
et rentabilité (marge réelle, marge estimée). Source unique : les écritures de dépenses ; chantiers.depenses est recalculé.
Achats : demandes de prix et comparatif d'offres, bons de commande validés par la direction (engagement automatique sur le chantier),
réceptions, stock, factures et règlements fournisseurs, dettes (fournisseurs.solde recalculé), historique par chantier.
Portail client : chaque client ne voit que ses devis (acceptation ou refus), factures, échéances, paiements, avancement,
documents partagés, demandes d'information et notifications ; accès revérifié à chaque action.

Projets : un projet regroupe les études (devis d'honoraires : architecture, ingénierie, sécurité incendie, efficacité énergétique,
étude de sol, frais de permis ; TVA facultative) et les chantiers (travaux). Rapport complet d'un projet jusqu'à une date choisie.
Équipe : membres du cabinet et intervenants externes ; un intervenant externe a un compte en lecture seule limité aux projets
qui lui sont affectés (jamais de finances, clients ni contrats). Pourcentages d'acompte / intermédiaire / solde fixés par
l'administrateur, projet par projet, après accord avec le client.

Lancer :  streamlit run app.py

Stockage
  - par défaut : un fichier Excel local (donnees_cabinet.xlsx) ;
  - Google Sheets : ajouter dans .streamlit/secrets.toml les clés
    "sheet_id" et [gcp_service_account] (voir LISEZMOI.md).
  - mode démonstration : données fictives gardées en mémoire, jamais enregistrées.

Espace client (inscription en ligne)
  - un client crée son compte sur la page de connexion ; il n'accède alors qu'à « Espace client »
    (enregistrer, modifier ou supprimer ses propres coordonnées, bouton WhatsApp) ;
  - le cabinet est prévenu par e-mail : ajouter dans .streamlit/secrets.toml
        [smtp]
        host = "smtp.exemple.com"
        port = 587
        user = "compte@exemple.com"
        password = "..."
        from = "PILOT-CABINET <compte@exemple.com>"   # facultatif
        security = "starttls"                           # "starttls", "ssl" ou "none"
        notify_to = "direction@exemple.com"             # facultatif
    sans cette section, l'alerte reste visible dans l'outil (cloche du tableau de bord) ;
  - lien public destiné aux clients : ajouter  demo_autorise = false  dans secrets.toml
    pour masquer le mode démonstration.

Sécurité (mode réel)
  - contrôles faits CÔTÉ SERVEUR à chaque opération : permissions nommées (PERMISSIONS), garde de chaque page,
    rôle relu depuis la base à chaque exécution ; le contournement des droits par table exige toujours une permission nommée (permission=...) ;
  - inscription avec code e-mail (15 min, 5 essais, usage unique) ; réinitialisation du mot de passe par code ;
  - verrouillage persistant (5 échecs : 15 min ; 10 en 24 h : 1 h), même pour un identifiant inconnu ;
  - sessions : expiration après inactivité et durée maximale, fermeture à distance, « me déconnecter partout » ;
  - double authentification TOTP (RFC 6238) obligatoire pour les administrateurs, codes de secours, secrets chiffrés ;
  - modifications concurrentes : verrou de fichier + détection d'une fiche changée par un autre utilisateur ;
  - données personnelles : durées de conservation, export d'un client, anonymisation, purge des traces techniques ;
  - l'export Excel et les sauvegardes n'incluent jamais mots de passe, secrets MFA, codes ni journal de connexion.
  - réglages facultatifs dans .streamlit/secrets.toml :
        cle_chiffrement = "phrase longue et secrète"   # chiffre les secrets MFA (fortement recommandé)
        [securite]
        inactivite_min = 30        # minutes
        duree_max_h = 12           # heures
        mfa_roles = ["Administrateur"]
        verification_email = true  # false : déconseillé
"""

from __future__ import annotations

import base64
import calendar
import contextlib
import functools
import json
import os
import struct
import sys
import hashlib
import hmac
import html
import io
import re
import secrets
import shutil
import smtplib
import ssl
import textwrap
import unicodedata
import threading
import time
import urllib.parse
import zlib
from email.message import EmailMessage
from datetime import date, datetime, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from fpdf import FPDF

# =============================================================================
# 1. PARAMÈTRES DU CABINET (à personnaliser)
# =============================================================================
CABINET = {
    "nom": "Cabinet d'Ingénierie Bâtiment",
    "adresse": "Ouagadougou, Burkina Faso",
    "telephone": "+226 00 00 00 00",
    "email": "contact@cabinet.bf",
    "ifu": "",
    "whatsapp": "",         # numéro WhatsApp du cabinet (par défaut : le téléphone)
    "email_alertes": "",    # adresse qui reçoit les nouveaux clients (par défaut : l'e-mail du cabinet)
}
SOURCE_EN_LIGNE = "Plateforme en ligne"
DEVISE = "FCFA"
TVA_DEFAUT = 18.0
# Valeurs par défaut modifiables dans la page Paramètres
PARAM = {"tva": TVA_DEFAUT, "marge": 20.0, "frais_generaux": 8.0, "acompte": 40.0, "intermediaire": 30.0, "relance_jours": 14.0}
PRIORITES = ["Haute", "Normale", "Basse"]
STATUTS_TACHE = ["À faire", "En cours", "Terminé"]
STATUTS_FOURNISSEUR = ["Actif", "En évaluation", "Suspendu"]
METEO = ["Ensoleillé", "Nuageux", "Pluie", "Orage", "Vent fort"]
STATUTS_SITUATION = ["Brouillon", "Soumise", "Validée", "Payée"]
STATUTS_OS = ["Émis", "Notifié", "Exécuté", "Annulé"]
STATUTS_AVENANT = ["Proposé", "Signé", "Refusé"]
STATUTS_DEPENSE = ["Payée", "Engagée", "Annulée"]   # Payée = sortie de caisse ; Engagée = commandée, pas encore payée
TYPES_FACTURE = ["Acompte", "Intermédiaire", "Solde"]
STATUTS_FACTURE = ["Émise", "Annulée"]
STATUTS_DEMANDE_PRIX = ["Ouverte", "Attribuée", "Annulée"]
STATUTS_COMMANDE = ["Brouillon", "Soumise", "Validée", "Refusée", "Annulée"]
MODES_REGLEMENT = ["Virement", "Chèque", "Espèces", "Orange Money", "Moov Money"]
STATUTS_DEMANDE_INFO = ["Nouvelle", "En cours", "Répondue", "Clôturée"]
DELAI_ENGAGEMENT_JOURS = 30   # échéance présumée d'une commande validée tant qu'aucune facture fournisseur n'est saisie
CATEGORIES_RISQUE = ["Technique", "Financier", "Délais", "Sécurité", "Météo", "Approvisionnement", "Administratif"]
STATUTS_RISQUE = ["Ouvert", "Maîtrisé", "Clos"]
TYPES_RECEPTION = ["Réception provisoire", "Réception définitive"]
STATUTS_RECEPTION = ["Planifiée", "Réalisée sans réserve", "Réalisée avec réserves", "Réserves levées"]
POSTES_EQUIPE = ["Ingénieur", "Technicien", "Conducteur de travaux", "Dessinateur", "Comptable", "Assistant(e)", "Autre"]
CATEGORIES_DOC = ["Plans & Calculs", "Procès-verbaux", "Devis & Contrats", "Factures", "Photos & Rapports", "Autre"]
EXTENSIONS_DOC = ["pdf", "docx", "doc", "xlsx", "xls", "jpg", "jpeg", "png", "dwg", "zip"]
PHOTO_PROFIL = "OIP.jpg"

# Version installée (.exe) : les données vivent dans un dossier de l'utilisateur (variable posée par le lanceur), jamais dans le programme.
DOSSIER = Path(os.environ.get("PILOT_CABINET_DONNEES") or Path(__file__).parent)
FICHIER_DONNEES = DOSSIER / "donnees_cabinet.xlsx"
DOSSIER_PHOTOS = DOSSIER / "PHOTO_CHANTIER"
DOSSIER_DOCUMENTS = DOSSIER / "DOCUMENTS"
DOSSIER_EQUIPE = DOSSIER / "PHOTOS_EQUIPE"
ANCIEN_DOSSIER_PHOTOS = DOSSIER / "photos"  # photos prises avec la première version

# Les versions de Streamlit antérieures à 1.50 n'ont pas width="stretch"
VERSION_ST = tuple(int(x) for x in st.__version__.split(".")[:2])
PLEINE_LARGEUR = {"width": "stretch"} if VERSION_ST >= (1, 50) else {"use_container_width": True}
DOSSIER_SAUVEGARDES = DOSSIER / "sauvegardes"

TYPES_CLIENT = ["Particulier", "Entreprise", "Promoteur immobilier", "Administration", "ONG"]
SOURCES = ["Recommandation", "Appel d'offres", "Facebook", "WhatsApp", "Site web",
           "Panneau de chantier", "Visite directe", "Autre"]
TYPES_PROJET = ["Villa", "Immeuble R+", "Bâtiment commercial", "Réhabilitation",
                "Étude technique", "Suivi et contrôle"]
STATUTS = ["En attente", "Validé", "Refusé"]
MOTIFS_REFUS = ["Prix trop élevé", "Concurrent retenu", "Projet abandonné",
                "Financement indisponible", "Sans réponse", "Autre"]
MODES_PAIEMENT = ["Espèces", "Virement", "Chèque", "Orange Money", "Moov Money"]
CATEGORIES_DEPENSE = ["Matériaux", "Main-d'œuvre", "Équipement", "Sous-traitance", "Transport",
                      "Divers chantier", "Frais généraux"]
TYPES_INTERACTION = ["Appel", "WhatsApp", "Visite", "E-mail", "Réunion"]

# Couleurs : palette catégorielle lisible, y compris par les daltoniens
# Thème sombre (tableau de bord BTP)
FOND, CARTE, BORD, TEXTE, TEXTE2 = "#0b1220", "#111a2e", "#1f2b45", "#e5e7eb", "#94a3b8"
BLEU, AQUA, JAUNE, ROUGE, GRIS = "#3b82f6", "#22c55e", "#f59e0b", "#ef4444", "#64748b"
VIOLET, CYAN = "#8b5cf6", "#06b6d4"
PALETTE = [BLEU, VIOLET, AQUA, JAUNE, "#ec4899", CYAN, "#f97316", "#84cc16"]
AFFICHER_BANDEAU = True  # False pour retirer le bandeau défilant en haut de page
INDICATIF_PAYS = "226"  # Burkina Faso : ajouté aux numéros à 8 chiffres pour WhatsApp
PAGES: dict = {}  # rempli au démarrage : sert aux liens entre pages

# =============================================================================
# 2. SCHÉMA DES TABLES  (s = texte, n = nombre, d = date)
# =============================================================================
SCHEMA = {
    "clients": {"id": "s", "date_creation": "d", "nom": "s", "type": "s", "telephone": "s",
                "email": "s", "ville": "s", "source": "s", "notes": "s", "message": "s", "anonymise_le": "s"},
    "devis": {"id": "s", "client_id": "s", "date_devis": "d", "objet": "s", "type_projet": "s",
              "materiaux": "n", "main_oeuvre": "n", "equipement": "n", "sous_traitance": "n",
              "frais_generaux_pct": "n", "marge_pct": "n", "tva_pct": "n", "cout_revient": "n",
              "prix_ht": "n", "prix_ttc": "n", "statut": "s", "date_decision": "d",
              "motif_refus": "s", "nature": "s", "conditions_paiement": "s", "conditions_date": "d", "conditions_notes": "s"},
    "honoraires": {"id": "s", "devis_id": "s", "prestation": "s", "libelle": "s", "montant": "n", "debours": "s"},
    "chantiers": {"id": "s", "devis_id": "s", "nom": "s", "localisation": "s", "responsable": "s",
                  "date_debut": "d", "date_fin_prevue": "d", "date_fin_reelle": "d",
                  "avancement": "n", "depenses": "n", "observations": "s", "nature": "s"},
    "echeances": {"id": "s", "devis_id": "s", "libelle": "s", "montant": "n", "date_echeance": "d"},
    "paiements": {"id": "s", "devis_id": "s", "date_paiement": "d", "montant": "n",
                  "mode": "s", "reference": "s", "facture_id": "s"},
    "factures": {"id": "s", "devis_id": "s", "chantier_id": "s", "numero": "s", "type": "s", "date_emission": "d",
                 "date_echeance": "d", "montant_ht": "n", "tva_pct": "n", "montant_ttc": "n", "statut": "s",
                 "echeance_id": "s", "notes": "s"},
    "marketing": {"id": "s", "date": "d", "source": "s", "montant": "n", "description": "s"},
    "photos": {"id": "s", "chantier_id": "s", "date": "d", "fichier": "s", "legende": "s"},
    "depenses": {"id": "s", "date": "d", "chantier_id": "s", "categorie": "s", "fournisseur": "s",
                 "description": "s", "montant": "n", "statut": "s", "date_paiement": "d", "date_echeance": "d", "achat_ref": "s"},
    "interactions": {"id": "s", "client_id": "s", "date": "d", "type": "s", "note": "s", "prochaine_action": "d"},
    "avancements": {"id": "s", "chantier_id": "s", "date": "d", "avancement": "n"},
    "utilisateurs": {"id": "s", "nom": "s", "identifiant": "s", "role": "s", "mot_de_passe": "s", "actif": "s", "client_id": "s",
                     "email": "s", "email_verifie": "s", "session_v": "n", "mfa_actif": "s", "mfa_secret": "s", "mfa_codes": "s",
                     "mfa_pas": "n", "consentement_le": "s", "membre_id": "s"},
    "jetons": {"id": "s", "identifiant": "s", "objet": "s", "code_hash": "s", "cree": "s", "expire": "s", "tentatives": "n", "utilise": "s"},
    "connexions": {"id": "s", "identifiant": "s", "date_heure": "s", "succes": "s", "evenement": "s"},
    "journal": {"id": "s", "date_heure": "s", "utilisateur": "s", "action": "s"},
    "taches": {"id": "s", "chantier_id": "s", "titre": "s", "description": "s", "responsable": "s", "priorite": "s",
               "statut": "s", "date_creation": "d", "date_echeance": "d"},
    "fournisseurs": {"id": "s", "nom": "s", "specialite": "s", "telephone": "s", "email": "s", "ville": "s",
                     "delai_jours": "n", "statut": "s", "notes": "s", "solde": "n", "solde_ouverture": "n"},
    "materiaux": {"id": "s", "fournisseur_id": "s", "materiau": "s", "unite": "s", "quantite": "n", "prix_unitaire": "n"},
    "documents": {"id": "s", "chantier_id": "s", "titre": "s", "categorie": "s", "date": "d", "fichier": "s",
                  "taille": "n", "auteur": "s", "visible_client": "s", "visible_externe": "s"},
    "equipe": {"id": "s", "nom": "s", "poste": "s", "telephone": "s", "email": "s", "specialite": "s", "actif": "s", "photo": "s",
               "type": "s", "organisation": "s"},
    "affectations": {"id": "s", "chantier_id": "s", "membre_id": "s", "fonction": "s", "date_debut": "d"},
    "phases": {"id": "s", "chantier_id": "s", "phase": "s", "ordre": "n", "date_debut": "d", "date_fin_prevue": "d",
               "date_fin_reelle": "d", "avancement": "n", "statut": "s"},
    "jalons": {"id": "s", "chantier_id": "s", "libelle": "s", "date_prevue": "d", "date_reelle": "d", "statut": "s", "commentaire": "s"},
    "journal_chantier": {"id": "s", "chantier_id": "s", "date": "d", "meteo": "s", "effectif": "n", "travaux": "s", "incidents": "s", "auteur": "s"},
    "situations": {"id": "s", "chantier_id": "s", "numero": "n", "date": "d", "libelle": "s", "montant_travaux": "n", "montant_valide": "n", "statut": "s"},
    "ordres_service": {"id": "s", "chantier_id": "s", "numero": "s", "date": "d", "objet": "s", "description": "s", "emis_par": "s", "statut": "s"},
    "avenants": {"id": "s", "chantier_id": "s", "numero": "n", "date": "d", "objet": "s", "montant": "n", "delai_jours": "n", "statut": "s"},
    "risques": {"id": "s", "chantier_id": "s", "description": "s", "categorie": "s", "probabilite": "n", "impact": "n", "mesure": "s",
                "responsable": "s", "statut": "s", "date": "d"},
    "receptions": {"id": "s", "chantier_id": "s", "type": "s", "date_prevue": "d", "date_reelle": "d", "statut": "s", "reserves": "s", "observations": "s"},
    "demandes_prix": {"id": "s", "chantier_id": "s", "materiau": "s", "unite": "s", "quantite": "n", "date": "d", "date_limite": "d",
                      "statut": "s", "notes": "s"},
    "offres_prix": {"id": "s", "demande_id": "s", "fournisseur_id": "s", "prix_unitaire": "n", "delai_jours": "n", "date_offre": "d",
                    "statut": "s", "notes": "s"},
    "commandes": {"id": "s", "numero": "s", "fournisseur_id": "s", "chantier_id": "s", "demande_id": "s", "date": "d", "date_livraison": "d",
                  "statut": "s", "cree_par": "s", "valide_par": "s", "date_validation": "d", "notes": "s"},
    "lignes_commande": {"id": "s", "commande_id": "s", "materiau": "s", "unite": "s", "quantite": "n", "prix_unitaire": "n"},
    "receptions_materiaux": {"id": "s", "commande_id": "s", "ligne_id": "s", "date": "d", "quantite": "n", "auteur": "s", "observations": "s"},
    "mouvements_stock": {"id": "s", "date": "d", "materiau": "s", "unite": "s", "type": "s", "quantite": "n", "prix_unitaire": "n",
                         "chantier_id": "s", "reference": "s", "auteur": "s", "notes": "s"},
    "factures_fournisseurs": {"id": "s", "fournisseur_id": "s", "commande_id": "s", "chantier_id": "s", "reference": "s", "date_facture": "d",
                              "date_echeance": "d", "montant_ttc": "n", "statut": "s", "notes": "s"},
    "reglements_fournisseurs": {"id": "s", "fournisseur_id": "s", "facture_id": "s", "date": "d", "montant": "n", "mode": "s", "reference": "s",
                                "statut": "s", "engagement_libere": "n", "depense_id": "s"},
    "demandes_info": {"id": "s", "client_id": "s", "devis_id": "s", "date": "d", "sujet": "s", "message": "s", "statut": "s",
                      "reponse": "s", "date_reponse": "d", "repondu_par": "s"},
    "decisions_devis": {"id": "s", "devis_id": "s", "client_id": "s", "date": "d", "decision": "s", "motif": "s", "commentaire": "s", "statut": "s"},
    "parametres": {"id": "s", "valeur": "s"},
}

# Rôles : pages visibles (par url_path) et tables modifiables (None = toutes)
PAGES_TOUTES = ["accueil", "clients", "devis", "chantiers", "fiche_chantier", "paiements", "factures", "taches", "calendrier", "documents",
                "fournisseurs", "achats", "equipe", "finance", "budget", "marketing", "prevision", "reporting", "parametres", "admin"]
ROLES = {
    "Administrateur": {"pages": PAGES_TOUTES, "ecriture": None,
                       "detail": "Accès complet, gestion des utilisateurs, paramètres, sauvegardes et journal."},
    "Gestionnaire": {"pages": [p for p in PAGES_TOUTES if p != "admin"], "ecriture": set(SCHEMA) - {"utilisateurs", "parametres"},
                     "detail": "Toute l'activité du cabinet, sans l'administration ni les paramètres."},
    "Chef de projet": {"pages": ["accueil", "clients", "devis", "chantiers", "fiche_chantier", "taches", "calendrier", "documents", "fournisseurs", "achats", "equipe", "parametres"],
                       "ecriture": {"clients", "devis", "chantiers", "echeances", "photos", "taches", "documents", "fournisseurs", "materiaux",
                                    "interactions", "avancements", "equipe", "phases", "jalons", "journal_chantier", "situations", "ordres_service",
                                    "avenants", "risques", "receptions", "demandes_prix", "offres_prix", "commandes", "lignes_commande",
                                    "receptions_materiaux", "mouvements_stock", "demandes_info", "decisions_devis", "honoraires", "affectations"},
                       "detail": "Clients, devis, projets, tâches, documents, fournisseurs et achats (sans validation ni paiement). Sans la finance."},
    "Comptable": {"pages": ["accueil", "paiements", "factures", "fiche_chantier", "fournisseurs", "achats", "calendrier", "finance", "budget", "reporting", "parametres"],
                  "ecriture": {"paiements", "factures", "depenses", "chantiers", "fournisseurs", "materiaux", "situations", "avenants",
                               "factures_fournisseurs", "reglements_fournisseurs"},
                  "detail": "Facturation, paiements, dépenses, trésorerie, budgets, créances et rapports financiers."},
    "Lecture seule": {"pages": ["accueil", "calendrier", "budget", "prevision", "reporting", "parametres"], "ecriture": set(),
                      "detail": "Consultation du tableau de bord, du budget, du calendrier, des prévisions et des rapports."},
    "Client": {"pages": ["espace_client", "portail"], "ecriture": {"clients"},
               "detail": "Compte créé par le client lui-même : « Espace client » (ses coordonnées) et « Mon portail » (uniquement ses devis, factures, projets et documents autorisés)."},
}
ROLES["Intervenant externe"] = {
    "pages": ["fiche_chantier", "taches", "documents"], "ecriture": set(),
    "detail": "Personne extérieure au cabinet (architecte, géotechnicien, bureau de contrôle...) : accès en lecture, uniquement aux projets "
              "qui lui sont affectés (fiche projet, ses tâches, documents partagés). Aucun accès aux finances, clients ni contrats."}
ROLES_PERSONNEL = [r for r in ROLES if r not in ("Client", "Intervenant externe")]


DEFAUTS_COLONNES = {"devis": {"nature": "Travaux"}, "chantiers": {"nature": "Travaux"}, "equipe": {"type": "Interne"}}


def normaliser(table: str, df: pd.DataFrame) -> pd.DataFrame:
    """Impose les colonnes et les types, quelle que soit la source de lecture."""
    out = pd.DataFrame(index=df.index)
    for col, typ in SCHEMA[table].items():
        s = df[col] if col in df.columns else pd.Series(None, index=df.index, dtype="object")
        if typ == "n":
            out[col] = pd.to_numeric(s, errors="coerce").fillna(0.0).astype(float)
        elif typ == "d":
            out[col] = pd.to_datetime(s, errors="coerce", format="ISO8601").dt.normalize()
        else:
            # le "=" initial est retiré pour qu'une saisie ne devienne jamais une formule
            out[col] = s.fillna("").astype(str).str.lstrip("=").str.strip()
    for col, valeur in DEFAUTS_COLONNES.get(table, {}).items():  # anciens classeurs : colonne absente ou vide
        out[col] = out[col].where(out[col] != "", valeur)
    return out[out["id"] != ""].reset_index(drop=True)


def serialiser(table: str, df: pd.DataFrame) -> pd.DataFrame:
    """Convertit une table typée vers des valeurs simples pour Excel / Sheets."""
    out = df[list(SCHEMA[table])].copy()
    for col, typ in SCHEMA[table].items():
        if typ == "d":
            out[col] = pd.to_datetime(out[col]).dt.strftime("%Y-%m-%d").fillna("")
    return out


def tables_vides() -> dict[str, pd.DataFrame]:
    return {t: normaliser(t, pd.DataFrame(columns=list(c))) for t, c in SCHEMA.items()}


# =============================================================================
# 3. COUCHE DE STOCKAGE
# =============================================================================
def lire_secret(cle: str):
    try:
        return st.secrets[cle]
    except Exception:  # pas de fichier secrets, ou clé absente
        # Version installée (.exe) : pas de mode démonstration, connexion obligatoire (sauf si demo_autorise = true dans secrets.toml).
        if cle == "demo_autorise" and os.environ.get("PILOT_CABINET_SANS_DEMO"):
            return False
        return None


def mode_sheets() -> bool:
    return bool(lire_secret("sheet_id") and lire_secret("gcp_service_account"))


@st.cache_resource
def verrou() -> threading.RLock:
    """Empêche deux utilisateurs d'écrire en même temps."""
    return threading.RLock()


@st.cache_resource
def classeur_google():
    import gspread
    gc = gspread.service_account_from_dict(dict(lire_secret("gcp_service_account")))
    return gc.open_by_key(lire_secret("sheet_id"))


@st.cache_data(ttl=60, show_spinner="Lecture des données...")
def lire_sheets() -> dict[str, pd.DataFrame]:
    feuilles = {ws.title: ws for ws in classeur_google().worksheets()}
    data = tables_vides()
    for t in SCHEMA:
        if t in feuilles:
            valeurs = feuilles[t].get_all_values()
            if len(valeurs) > 1:
                data[t] = normaliser(t, pd.DataFrame(valeurs[1:], columns=valeurs[0]))
    recalculer_agregats(data, migrer=True)
    return data


def lire_excel() -> dict[str, pd.DataFrame]:
    data = tables_vides()
    if FICHIER_DONNEES.exists():
        feuilles = pd.read_excel(FICHIER_DONNEES, sheet_name=None, dtype=str)
        for t in SCHEMA:
            if t in feuilles:
                data[t] = normaliser(t, feuilles[t])
    recalculer_agregats(data, migrer=True)
    return data


def ecrire_excel(data: dict[str, pd.DataFrame]) -> None:
    if FICHIER_DONNEES.exists():  # une sauvegarde par jour, avant modification
        DOSSIER_SAUVEGARDES.mkdir(exist_ok=True)
        copie = DOSSIER_SAUVEGARDES / f"donnees_{date.today():%Y%m%d}.xlsx"
        if not copie.exists():
            shutil.copy2(FICHIER_DONNEES, copie)
    temporaire = FICHIER_DONNEES.with_suffix(".tmp.xlsx")
    with pd.ExcelWriter(temporaire, engine="openpyxl") as writer:
        for t in SCHEMA:
            serialiser(t, data[t]).to_excel(writer, sheet_name=t, index=False)
    temporaire.replace(FICHIER_DONNEES)  # remplacement en une seule opération


def ecrire_sheets(table: str, df: pd.DataFrame) -> None:
    import gspread
    classeur = classeur_google()
    valeurs = [list(SCHEMA[table])] + serialiser(table, df).values.tolist()
    try:
        ws = classeur.worksheet(table)
    except gspread.WorksheetNotFound:
        ws = classeur.add_worksheet(table, rows=len(valeurs), cols=len(SCHEMA[table]))
    if ws.row_count < len(valeurs):
        ws.resize(rows=len(valeurs))
    ws.update(values=valeurs, range_name="A1", value_input_option="RAW")
    ws.resize(rows=max(len(valeurs), 2))  # retire les anciennes lignes en trop
    if len(valeurs) == 1:
        ws.batch_clear(["2:2"])


def est_demo() -> bool:
    return st.session_state.get("demo", True)


def charger() -> dict[str, pd.DataFrame]:
    if est_demo():
        if "donnees_demo" not in st.session_state:
            st.session_state.donnees_demo = generer_demo()
        return st.session_state.donnees_demo
    return lire_sheets() if mode_sheets() else lire_excel()


class ConflitModification(Exception):
    """Une fiche a été modifiée par quelqu'un d'autre depuis son affichage."""


class PermissionRefusee(Exception):
    pass


_ctx = threading.local()  # contexte de l'écriture en cours (vue affichée, état frais)


@contextlib.contextmanager
def verrou_fichier(delai: float = 10.0):
    """Verrou inter-processus sur le fichier Excel : deux sessions (ou deux serveurs) n'écrivent jamais en même temps."""
    chemin = FICHIER_DONNEES.with_suffix(".lock")
    debut = time.time()
    while True:
        try:
            fd = os.open(str(chemin), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(fd, str(os.getpid()).encode())
            os.close(fd)
            break
        except FileExistsError:
            try:
                if time.time() - chemin.stat().st_mtime > 60:  # verrou abandonné (plantage) : on le reprend
                    chemin.unlink(missing_ok=True)
                    continue
            except OSError:
                pass
            if time.time() - debut > delai:
                raise TimeoutError("fichier de données occupé")
            time.sleep(0.1)
    try:
        yield
    finally:
        chemin.unlink(missing_ok=True)


COLONNES_IGNOREES = {"chantiers": {"depenses"}, "fournisseurs": {"solde"}, "utilisateurs": {"mfa_pas"}}  # colonnes calculées / techniques
TABLES_SENSIBLES = {"utilisateurs", "jetons", "connexions"}


def empreintes(table: str, df: pd.DataFrame) -> dict:
    """Empreinte de chaque ligne (id -> hachage) hors colonnes calculées : détecte les modifications concurrentes."""
    if df.empty:
        return {}
    df = df.drop(columns=[c for c in COLONNES_IGNOREES.get(table, ()) if c in df.columns]).astype(str)
    return dict(zip(df["id"], pd.util.hash_pandas_object(df, index=False).astype(str)))


def controler_concurrence(table: str, ident: str) -> None:
    """Refuse de modifier une ligne que quelqu'un d'autre a changée depuis que l'utilisateur l'a vue."""
    vue = getattr(_ctx, "vue", None)
    if not vue or table in vue.get("exclues", ()):
        return
    avant = vue["prec"].get(table, {}).get(ident)
    if avant is not None and vue["frais"].get(table, {}).get(ident) != avant:
        raise ConflitModification(f"La fiche {ident} a été modifiée par un autre utilisateur depuis son affichage. "
                                  "Les données à jour viennent d'être rechargées : vérifiez-les puis recommencez.")


def memoriser_vue(data: dict) -> None:
    """Mémorise ce que l'utilisateur voit à chaque affichage (mode réel) pour détecter les conflits à l'enregistrement."""
    if est_demo():
        return
    st.session_state["_vue_prec"] = st.session_state.get("_vue_cour", {})
    st.session_state["_vue_cour"] = {t: empreintes(t, data[t]) for t in SCHEMA if t not in TABLES_SENSIBLES}


def modifier(operation, action: str = "", ignorer_droits: bool = False, permission: str | None = None, journaliser: bool = True) -> None:
    """Applique `operation` sur une copie des données, contrôle les droits, enregistre et journalise.

    `operation(data)` modifie le dictionnaire et renvoie la liste des tables modifiées.
    `permission` : permission métier nommée (voir PERMISSIONS), vérifiée AVANT d'exécuter l'opération.
    `ignorer_droits` n'est admis qu'avec une permission nommée : on remplace le contrôle par table, jamais on ne le supprime.
    """
    if ignorer_droits and not permission:
        raise ValueError("ignorer_droits=True exige une permission nommée (permission=...).")
    if permission:
        exiger(permission)
    try:
        with verrou():
            with (contextlib.nullcontext() if est_demo() or mode_sheets() else verrou_fichier()):
                _modifier_interne(operation, action, ignorer_droits, journaliser)
    except TimeoutError:
        st.error("Le fichier de données est utilisé par un autre enregistrement. Réessayez dans quelques secondes.")
        st.stop()
    except ConflitModification as e:
        st.session_state["_alerte"] = str(e)
        st.rerun()
    finally:
        _ctx.vue = None


def _modifier_interne(operation, action: str, ignorer_droits: bool, journaliser: bool) -> None:
    if not est_demo() and mode_sheets():
        lire_sheets.clear()
    data = charger()
    travail = dict(data)  # copie : rien n'est changé si les droits manquent
    if not est_demo():
        _ctx.vue = {"prec": st.session_state.get("_vue_prec") or {}, "exclues": TABLES_SENSIBLES,
                    "frais": {t: empreintes(t, data[t]) for t in SCHEMA if t not in TABLES_SENSIBLES}}
    touchees = list(operation(travail) or [])
    if not touchees:
        return
    if not ignorer_droits and not ecriture_autorisee(touchees):
        st.error("Votre rôle ne permet pas cette modification.")
        st.stop()
    for derivee in recalculer_agregats(travail):  # tables dérivées : toujours recalculées, jamais saisies
        if derivee not in touchees:
            touchees.append(derivee)
    if journaliser and "journal" not in touchees:
        utilisateur = utilisateur_courant()
        ajouter(travail, "journal", "JN", {
            "date_heure": f"{datetime.now():%Y-%m-%d %H:%M:%S}", "utilisateur": utilisateur["nom"] or "système",
            "action": action or "Modification : " + ", ".join(touchees)})
        travail["journal"] = travail["journal"].tail(3000).reset_index(drop=True)
        touchees.append("journal")
    if "connexions" in touchees:
        travail["connexions"] = travail["connexions"].tail(5000).reset_index(drop=True)  # borne la taille du journal de connexion
    if est_demo():
        data.update({t: travail[t] for t in touchees})
        return
    try:
        if mode_sheets():
            for t in touchees:
                ecrire_sheets(t, travail[t])
            lire_sheets.clear()
        else:
            ecrire_excel(travail)
    except PermissionError:
        st.error("Enregistrement impossible : fermez le fichier Excel puis recommencez.")
        st.stop()
    for vue in ("_vue_prec", "_vue_cour"):  # ses propres modifications ne sont pas des conflits
        if isinstance(st.session_state.get(vue), dict):
            for t in touchees:
                if t not in TABLES_SENSIBLES:
                    st.session_state[vue][t] = empreintes(t, travail[t])


def nouvel_id(df: pd.DataFrame, prefixe: str) -> str:
    numeros = df["id"].str.extract(r"(\d+)$")[0].dropna().astype(int)
    return f"{prefixe}-{(numeros.max() + 1 if len(numeros) else 1):04d}"


def ajouter(data: dict, table: str, prefixe: str, ligne: dict) -> str:
    ligne = {"id": nouvel_id(data[table], prefixe), **ligne}
    nouveau = normaliser(table, pd.DataFrame([ligne]))
    data[table] = nouveau if data[table].empty else pd.concat([data[table], nouveau], ignore_index=True)
    return ligne["id"]


def maj(data: dict, table: str, ident: str, valeurs: dict) -> None:
    controler_concurrence(table, ident)
    df = data[table].copy()
    i = df.index[df["id"] == ident]
    for col, val in valeurs.items():
        if SCHEMA[table][col] == "d":
            val = pd.Timestamp(val) if val else pd.NaT
        elif SCHEMA[table][col] == "n":
            val = float(val)
        else:
            val = str(val).lstrip("=").strip()
        df.loc[i, col] = val
    data[table] = df


def supprimer(data: dict, table: str, ident: str) -> None:
    controler_concurrence(table, ident)
    data[table] = data[table][data[table]["id"] != ident].reset_index(drop=True)


# ---- Comptabilité de gestion : une seule source de vérité pour les dépenses -------------------
def dep_statut(df: pd.DataFrame) -> pd.Series:
    """Statut normalisé d'une écriture de dépense (un statut vide ou inconnu = ancienne saisie, donc payée)."""
    st_ = df["statut"].astype(str).str.strip()
    return st_.where(st_.isin(STATUTS_DEPENSE), "Payée")


def depenses_detail(data: dict) -> pd.DataFrame:
    """Écritures non annulées (payées + engagées), avec le statut normalisé et la date de caisse."""
    dep = data["depenses"].copy()
    dep["statut"] = dep_statut(dep)
    dep = dep[dep["statut"] != "Annulée"].copy()
    dep["date_caisse"] = dep["date_paiement"].where(dep["date_paiement"].notna(), dep["date"])
    return dep


def depenses_caisse(data: dict) -> pd.DataFrame:
    """Sorties d'argent réelles : dépenses payées, datées du jour du paiement (champ `date`)."""
    d = depenses_detail(data)
    d = d[d["statut"] == "Payée"].copy()
    d["date"] = d["date_caisse"]
    return d


def dettes_fournisseurs(data: dict, migrer: bool = False) -> pd.DataFrame:
    """Par fournisseur : solde d'ouverture, factures, règlements et dette = ouverture + factures - règlements.

    `migrer` : un ancien fichier n'a que le champ `solde` ; sans facture ni règlement, il devient le solde d'ouverture."""
    fr = data["fournisseurs"].set_index("id")
    ff = data["factures_fournisseurs"]
    ff = ff[ff["statut"] != "Annulée"]
    rg = data["reglements_fournisseurs"]
    rg = rg[rg["statut"] != "Annulé"]
    fact = ff.groupby("fournisseur_id")["montant_ttc"].sum().reindex(fr.index).fillna(0.0)
    regl = rg.groupby("fournisseur_id")["montant"].sum().reindex(fr.index).fillna(0.0)
    ouv = fr["solde_ouverture"].astype(float).copy()
    if migrer:
        masque = (ouv <= 0) & (fr["solde"] > 0) & (fact <= 0) & (regl <= 0)
        ouv[masque] = fr.loc[masque, "solde"]
    out = pd.DataFrame({"ouverture": ouv, "factures": fact, "reglements": regl})
    out["dette"] = out["ouverture"] + out["factures"] - out["reglements"]
    return out


def recalculer_agregats(data: dict, migrer: bool = False) -> list[str]:
    """Champs dérivés, recalculés à partir des écritures (jamais saisis) : chantiers.depenses et fournisseurs.solde.
    Renvoie la liste des tables modifiées."""
    modifiees: list[str] = []
    ch = data["chantiers"]
    if not ch.empty:
        total = depenses_detail(data).groupby("chantier_id")["montant"].sum()
        nouveau = ch["id"].map(total).fillna(0.0).astype(float).values
        if not np.allclose(nouveau, ch["depenses"].values.astype(float), atol=0.005):
            data["chantiers"] = ch.assign(depenses=nouveau)
            modifiees.append("chantiers")
    fr = data["fournisseurs"]
    if not fr.empty:
        det = dettes_fournisseurs(data, migrer)
        dette = det["dette"].reindex(fr["id"]).values
        ouv = det["ouverture"].reindex(fr["id"]).values
        if not (np.allclose(dette, fr["solde"].values.astype(float), atol=0.005) and np.allclose(ouv, fr["solde_ouverture"].values.astype(float), atol=0.005)):
            data["fournisseurs"] = fr.assign(solde=dette, solde_ouverture=ouv)
            modifiees.append("fournisseurs")
    return modifiees


# ---- Processus d'achat : calculs ------------------------------------------------------------------
def cle_materiau(materiau, unite) -> str:
    return f"{espaces(materiau).lower()}|{espaces(unite).lower()}"


def numero_document(df: pd.DataFrame, colonne: str, prefixe: str, quand) -> str:
    """Numérotation continue par année (PREFIXE-AAAA-NNNN) ; les documents annulés gardent leur numéro."""
    an = pd.Timestamp(quand).year
    nums = df[colonne].str.extract(rf"^{prefixe}-{an}-(\d+)$")[0].dropna().astype(int)
    return f"{prefixe}-{an}-{(int(nums.max()) + 1 if len(nums) else 1):04d}"


def situation_commandes(data: dict) -> pd.DataFrame:
    """Une ligne par commande : montant, réception, facturation, paiement et engagement restant."""
    cols = ["id", "numero", "fournisseur_id", "fournisseur", "chantier_id", "date", "date_livraison", "statut", "montant", "montant_recu",
            "qte", "qte_recue", "taux_reception", "statut_reception", "facture", "paye", "engage_restant", "livraison_en_retard", "ecart_facture_recu"]
    cmd = data["commandes"]
    if cmd.empty:
        return pd.DataFrame(columns=cols)
    lg = data["lignes_commande"].copy()
    lg["montant"] = lg["quantite"] * lg["prix_unitaire"]
    recu = data["receptions_materiaux"].groupby("ligne_id")["quantite"].sum()
    lg["recu"] = lg["id"].map(recu).fillna(0.0)
    lg["montant_recu"] = lg["recu"] * lg["prix_unitaire"]
    lg["complet"] = lg["recu"] >= lg["quantite"] - 1e-9
    g = lg.groupby("commande_id")
    r = cmd.copy()
    r["montant"] = r["id"].map(g["montant"].sum()).fillna(0.0)
    r["montant_recu"] = r["id"].map(g["montant_recu"].sum()).fillna(0.0)
    r["qte"] = r["id"].map(g["quantite"].sum()).fillna(0.0)
    r["qte_recue"] = r["id"].map(g["recu"].sum()).fillna(0.0)
    r["taux_reception"] = np.where(r["qte"] > 0, np.minimum(r["qte_recue"] / r["qte"].replace(0, np.nan), 1.0) * 100, 0.0)
    complet = g["complet"].all()
    nb = g.size()

    def etat(row) -> str:
        if row["statut"] != "Validée":
            return ""
        if row["qte_recue"] <= 1e-9:
            return "Non reçue"
        return "Reçue" if bool(complet.get(row["id"], False)) and nb.get(row["id"], 0) > 0 else "Partielle"

    r["statut_reception"] = r.apply(etat, axis=1)
    ff = data["factures_fournisseurs"]
    ff = ff[ff["statut"] != "Annulée"]
    r["facture"] = r["id"].map(ff.groupby("commande_id")["montant_ttc"].sum()).fillna(0.0)
    rg = data["reglements_fournisseurs"]
    rg = rg[rg["statut"] != "Annulé"]
    paye_f = rg.groupby("facture_id")["montant"].sum()
    ff = ff.assign(paye=ff["id"].map(paye_f).fillna(0.0))
    r["paye"] = r["id"].map(ff.groupby("commande_id")["paye"].sum()).fillna(0.0)
    dd = depenses_detail(data)
    eng = dd[dd["statut"] == "Engagée"].groupby("achat_ref")["montant"].sum()
    r["engage_restant"] = r["id"].map(eng).fillna(0.0)
    auj = pd.Timestamp(date.today())
    r["livraison_en_retard"] = (r["statut"] == "Validée") & (r["statut_reception"] != "Reçue") & r["date_livraison"].notna() & (r["date_livraison"] < auj)
    r["ecart_facture_recu"] = np.where(r["statut"] == "Validée", np.maximum(r["facture"] - r["montant_recu"], 0.0), 0.0)
    r["fournisseur"] = r["fournisseur_id"].map(data["fournisseurs"].set_index("id")["nom"]).fillna("?")
    return r[cols]


def situation_factures_fournisseurs(data: dict) -> pd.DataFrame:
    cols = list(data["factures_fournisseurs"].columns) + ["paye", "reste", "statut_paiement", "jours_retard", "fournisseur", "numero_commande"]
    ff = data["factures_fournisseurs"].copy()
    if ff.empty:
        return pd.DataFrame(columns=cols)
    rg = data["reglements_fournisseurs"]
    rg = rg[rg["statut"] != "Annulé"]
    ff["paye"] = ff["id"].map(rg.groupby("facture_id")["montant"].sum()).fillna(0.0)
    ff["reste"] = (ff["montant_ttc"] - ff["paye"]).clip(lower=0.0)
    ff.loc[ff["statut"] == "Annulée", ["reste"]] = 0.0
    auj = pd.Timestamp(date.today())

    def etat(r) -> str:
        if r["statut"] == "Annulée":
            return "Annulée"
        if r["reste"] <= 0.5:
            return "Payée"
        if pd.notna(r["date_echeance"]) and r["date_echeance"] < auj:
            return "En retard"
        return "Partielle" if r["paye"] > 0.5 else "À payer"

    ff["statut_paiement"] = ff.apply(etat, axis=1)
    ff["jours_retard"] = np.where(ff["statut_paiement"] == "En retard", (auj - ff["date_echeance"]).dt.days, 0).astype(int)
    ff["fournisseur"] = ff["fournisseur_id"].map(data["fournisseurs"].set_index("id")["nom"]).fillna("?")
    ff["numero_commande"] = ff["commande_id"].map(data["commandes"].set_index("id")["numero"]).fillna("")
    return ff[cols]


def ouverture_restante(data: dict, fid: str) -> float:
    """Part du solde d'ouverture (dettes antérieures) non encore réglée."""
    fr = data["fournisseurs"].set_index("id")
    if fid not in fr.index:
        return 0.0
    rg = data["reglements_fournisseurs"]
    rg = rg[(rg["fournisseur_id"] == fid) & (rg["statut"] != "Annulé") & (rg["facture_id"] == "")]
    return max(float(fr.at[fid, "solde_ouverture"]) - float(rg["montant"].sum()), 0.0)


def stock_actuel(data: dict) -> pd.DataFrame:
    cols = ["materiau", "unite", "entrees", "sorties", "stock", "pmp", "valeur"]
    mv = data["mouvements_stock"]
    if mv.empty:
        return pd.DataFrame(columns=cols)
    mv = mv.assign(cle=[cle_materiau(a, b) for a, b in zip(mv["materiau"], mv["unite"])])
    mv["ent"] = np.where(mv["type"] == "Entrée", mv["quantite"], 0.0)
    mv["sor"] = np.where(mv["type"] == "Sortie", mv["quantite"], 0.0)
    mv["val_ent"] = mv["ent"] * mv["prix_unitaire"]
    g = mv.groupby("cle")
    out = pd.DataFrame({"materiau": g["materiau"].first(), "unite": g["unite"].first(), "entrees": g["ent"].sum(), "sorties": g["sor"].sum(),
                        "val_ent": g["val_ent"].sum()})
    out["stock"] = out["entrees"] - out["sorties"]
    out["pmp"] = np.where(out["entrees"] > 0, out["val_ent"] / out["entrees"].replace(0, np.nan), 0.0)
    out["valeur"] = out["stock"].clip(lower=0) * out["pmp"]
    return out.reset_index(drop=True)[cols]


def comparatif_offres(data: dict, demande_id: str) -> pd.DataFrame:
    """Offres d'une demande de prix classées par prix total ; écart par rapport à la moins chère."""
    of = data["offres_prix"]
    of = of[(of["demande_id"] == demande_id) & (of["statut"] != "Annulée")]
    dm = data["demandes_prix"].set_index("id")
    if of.empty or demande_id not in dm.index:
        return pd.DataFrame(columns=["id", "fournisseur_id", "fournisseur", "prix_unitaire", "total", "delai_jours", "ecart_pct", "statut", "rang"])
    qte = float(dm.at[demande_id, "quantite"])
    r = of.copy()
    r["fournisseur"] = r["fournisseur_id"].map(data["fournisseurs"].set_index("id")["nom"]).fillna("?")
    r["total"] = r["prix_unitaire"] * qte
    mini = r["total"].min()
    r["ecart_pct"] = np.where(mini > 0, (r["total"] - mini) / mini * 100, 0.0)
    r = r.sort_values(["total", "delai_jours"]).reset_index(drop=True)
    r["rang"] = np.arange(1, len(r) + 1)
    return r[["id", "fournisseur_id", "fournisseur", "prix_unitaire", "total", "delai_jours", "ecart_pct", "statut", "rang"]]


def historique_prix(data: dict) -> pd.DataFrame:
    """Prix unitaires réellement commandés (commandes validées) par matériau et fournisseur."""
    cmd = data["commandes"]
    cmd = cmd[cmd["statut"] == "Validée"]
    lg = data["lignes_commande"].merge(cmd[["id", "fournisseur_id", "date"]], left_on="commande_id", right_on="id", suffixes=("", "_c"))
    cols = ["materiau", "unite", "fournisseur", "nb", "dernier_prix", "prix_moyen", "prix_min", "derniere_date"]
    if lg.empty:
        return pd.DataFrame(columns=cols)
    lg["cle"] = [cle_materiau(a, b) for a, b in zip(lg["materiau"], lg["unite"])]
    lg = lg.sort_values("date")
    g = lg.groupby(["cle", "fournisseur_id"])
    out = pd.DataFrame({"materiau": g["materiau"].first(), "unite": g["unite"].first(), "nb": g.size(), "dernier_prix": g["prix_unitaire"].last(),
                        "prix_moyen": g.apply(lambda x: float((x["prix_unitaire"] * x["quantite"]).sum() / x["quantite"].sum()) if x["quantite"].sum() else 0.0),
                        "prix_min": g["prix_unitaire"].min(), "derniere_date": g["date"].last()}).reset_index()
    out["fournisseur"] = out["fournisseur_id"].map(data["fournisseurs"].set_index("id")["nom"]).fillna("?")
    return out[cols].sort_values(["materiau", "dernier_prix"]).reset_index(drop=True)


def achats_par_chantier(data: dict) -> pd.DataFrame:
    """Commandes validées rattachées à un chantier : montant, reçu, facturé, payé, engagement restant."""
    sc = situation_commandes(data)
    sc = sc[(sc["statut"] == "Validée") & (sc["chantier_id"] != "")]
    return sc


# ---- Processus d'achat : opérations (toujours appelées dans modifier ; renvoient un message d'erreur ou "") ----
def total_commande(d: dict, cid: str) -> float:
    lg = d["lignes_commande"]
    lg = lg[lg["commande_id"] == cid]
    return float((lg["quantite"] * lg["prix_unitaire"]).sum())


def valider_commande(d: dict, cid: str, par: str, quand=None, forcer: bool = False) -> str:
    quand = pd.Timestamp(quand or date.today())
    cmd = d["commandes"].set_index("id")
    if cid not in cmd.index:
        return "Commande introuvable."
    c = cmd.loc[cid]
    if c["statut"] not in ("Brouillon", "Soumise"):
        return "Cette commande n'est plus en attente de validation."
    lg = d["lignes_commande"][d["lignes_commande"]["commande_id"] == cid]
    total = total_commande(d, cid)
    if lg.empty or total <= 0 or (lg["quantite"] <= 0).any() or (lg["prix_unitaire"] <= 0).any():
        return "La commande doit comporter des lignes avec une quantité et un prix positifs."
    fr = d["fournisseurs"].set_index("id")
    if c["fournisseur_id"] not in fr.index:
        return "Fournisseur introuvable."
    if fr.at[c["fournisseur_id"], "statut"] == "Suspendu":
        return "Ce fournisseur est suspendu : réactivez-le ou choisissez-en un autre."
    if c["chantier_id"]:
        bc = budgets_chantiers(d).set_index("id")
        if c["chantier_id"] in bc.index and total > float(bc.at[c["chantier_id"], "reste_a_engager"]) + 0.5 and not forcer:
            return (f"Cette commande ({fcfa(total)}) dépasse le reste à engager du projet ({fcfa(bc.at[c['chantier_id'], 'reste_a_engager'])}). "
                    "Cochez « Valider malgré le dépassement » pour confirmer.")
    numero = c["numero"] or numero_document(d["commandes"], "numero", "BC", quand)
    maj(d, "commandes", cid, {"numero": numero, "statut": "Validée", "valide_par": par, "date_validation": quand})
    ajouter(d, "depenses", "DE", {"date": quand, "chantier_id": c["chantier_id"], "categorie": "Matériaux" if c["chantier_id"] else "Frais généraux",
                                  "fournisseur": fr.at[c["fournisseur_id"], "nom"], "description": f"Commande {numero}", "montant": total,
                                  "statut": "Engagée", "date_echeance": quand + pd.Timedelta(days=DELAI_ENGAGEMENT_JOURS), "achat_ref": cid})
    return ""


def annuler_commande(d: dict, cid: str) -> str:
    cmd = d["commandes"].set_index("id")
    if cid not in cmd.index:
        return "Commande introuvable."
    statut = cmd.at[cid, "statut"]
    if statut in ("Annulée", "Refusée"):
        return "Cette commande est déjà clôturée."
    if statut == "Validée":
        if (d["receptions_materiaux"]["commande_id"] == cid).any():
            return "Des matériaux ont déjà été réceptionnés : la commande ne peut plus être annulée."
        ff = d["factures_fournisseurs"]
        if ((ff["commande_id"] == cid) & (ff["statut"] != "Annulée")).any():
            return "Une facture fournisseur est rattachée à cette commande : annulez-la d'abord."
        dep = d["depenses"].copy()
        m = (dep["achat_ref"] == cid) & (dep_statut(dep) == "Engagée")
        dep.loc[m, "statut"] = "Annulée"
        d["depenses"] = dep
    maj(d, "commandes", cid, {"statut": "Annulée"})
    return ""


def enregistrer_reception(d: dict, ligne_id: str, qte: float, quand, auteur: str, obs: str = "", direct: bool = False) -> str:
    quand = pd.Timestamp(quand)
    lg = d["lignes_commande"].set_index("id")
    if ligne_id not in lg.index:
        return "Ligne de commande introuvable."
    ligne = lg.loc[ligne_id]
    cmd = d["commandes"].set_index("id")
    c = cmd.loc[ligne["commande_id"]] if ligne["commande_id"] in cmd.index else None
    if c is None or c["statut"] != "Validée":
        return "Seule une commande validée peut être réceptionnée."
    if not qte or qte <= 0:
        return "La quantité reçue doit être positive."
    deja = float(d["receptions_materiaux"].query("ligne_id == @ligne_id")["quantite"].sum())
    reste = float(ligne["quantite"]) - deja
    if qte > reste + 1e-9:
        return f"Quantité trop élevée : il reste {reste:g} {ligne['unite']} à recevoir sur cette ligne."
    if quand > pd.Timestamp(date.today()):
        return "La date de réception ne peut pas être dans le futur."
    if pd.notna(c["date_validation"]) and quand < c["date_validation"]:
        return f"La réception ne peut pas précéder la validation de la commande ({c['date_validation']:%d/%m/%Y})."
    rid = ajouter(d, "receptions_materiaux", "RM", {"commande_id": ligne["commande_id"], "ligne_id": ligne_id, "date": quand, "quantite": qte,
                                                    "auteur": auteur, "observations": obs})
    base = {"date": quand, "materiau": ligne["materiau"], "unite": ligne["unite"], "quantite": qte, "prix_unitaire": ligne["prix_unitaire"], "auteur": auteur}
    ajouter(d, "mouvements_stock", "MS", {**base, "type": "Entrée", "chantier_id": "", "reference": rid, "notes": f"Réception {c['numero']}"})
    if direct and c["chantier_id"]:
        ajouter(d, "mouvements_stock", "MS", {**base, "type": "Sortie", "chantier_id": c["chantier_id"], "reference": rid, "notes": "Livraison directe au chantier"})
    return ""


def sortie_stock(d: dict, materiau: str, unite: str, qte: float, quand, chantier_id: str, auteur: str, notes: str = "") -> str:
    quand = pd.Timestamp(quand)
    if not qte or qte <= 0:
        return "La quantité doit être positive."
    if quand > pd.Timestamp(date.today()):
        return "La date ne peut pas être dans le futur."
    st_ = stock_actuel(d)
    k = cle_materiau(materiau, unite)
    dispo = float(st_[[cle_materiau(a, b) == k for a, b in zip(st_["materiau"], st_["unite"])]]["stock"].sum()) if len(st_) else 0.0
    if qte > dispo + 1e-9:
        return f"Stock insuffisant : {dispo:g} {unite} disponible(s)."
    if chantier_id and chantier_id not in set(d["chantiers"]["id"]):
        return "Projet introuvable."
    ajouter(d, "mouvements_stock", "MS", {"date": quand, "materiau": materiau, "unite": unite, "type": "Sortie", "quantite": qte, "prix_unitaire": 0.0,
                                          "chantier_id": chantier_id, "reference": "", "auteur": auteur, "notes": notes})
    return ""


REF_FACTURE_FOURN = re.compile(r"[A-Za-z0-9][A-Za-z0-9 /_.\-]{0,39}")


def enregistrer_facture_fournisseur(d: dict, fid: str, commande_id: str, reference: str, quand, echeance, montant: float, chantier_id: str = "",
                                    notes: str = "", categorie: str = "Matériaux") -> str:
    quand, echeance = pd.Timestamp(quand), pd.Timestamp(echeance)
    fr = d["fournisseurs"].set_index("id")
    if fid not in fr.index:
        return "Fournisseur introuvable."
    reference = espaces(reference)
    if not REF_FACTURE_FOURN.fullmatch(reference):
        return "La référence de la facture est obligatoire (lettres, chiffres, espaces, / _ . - ; 40 caractères maximum)."
    ff = d["factures_fournisseurs"]
    ff_act = ff[(ff["statut"] != "Annulée") & (ff["fournisseur_id"] == fid)]
    if (ff_act["reference"].str.lower() == reference.lower()).any():
        return "Une facture de ce fournisseur porte déjà cette référence."
    if not montant or montant <= 0:
        return "Le montant de la facture doit être positif."
    if quand > pd.Timestamp(date.today()):
        return "La date de la facture ne peut pas être dans le futur."
    if echeance < quand:
        return "L'échéance ne peut pas précéder la date de la facture."
    if commande_id:
        cmd = d["commandes"].set_index("id")
        if commande_id not in cmd.index or cmd.at[commande_id, "fournisseur_id"] != fid:
            return "Cette commande n'appartient pas à ce fournisseur."
        if cmd.at[commande_id, "statut"] != "Validée":
            return "Seule une commande validée peut être facturée."
        deja = float(ff_act[ff_act["commande_id"] == commande_id]["montant_ttc"].sum())
        total = total_commande(d, commande_id)
        if deja + montant > total + 0.5:
            return f"Le montant dépasse la commande ({fcfa(total)}) : reste à facturer {fcfa(max(total - deja, 0))}."
        chantier_id = cmd.at[commande_id, "chantier_id"]
    elif chantier_id and chantier_id not in set(d["chantiers"]["id"]):
        return "Projet introuvable."
    nid = ajouter(d, "factures_fournisseurs", "FF", {"fournisseur_id": fid, "commande_id": commande_id, "chantier_id": chantier_id, "reference": reference,
                                                      "date_facture": quand, "date_echeance": echeance, "montant_ttc": montant, "statut": "Enregistrée", "notes": notes})
    if not commande_id:  # achat sans bon de commande : la dette crée l'engagement de dépense
        ajouter(d, "depenses", "DE", {"date": quand, "chantier_id": chantier_id, "categorie": categorie if chantier_id else "Frais généraux",
                                      "fournisseur": fr.at[fid, "nom"], "description": f"Facture {reference}", "montant": montant, "statut": "Engagée",
                                      "date_echeance": echeance, "achat_ref": nid})
    return ""


def annuler_facture_fournisseur(d: dict, ffid: str) -> str:
    ff = d["factures_fournisseurs"].set_index("id")
    if ffid not in ff.index or ff.at[ffid, "statut"] == "Annulée":
        return "Facture introuvable ou déjà annulée."
    rg = d["reglements_fournisseurs"]
    if ((rg["facture_id"] == ffid) & (rg["statut"] != "Annulé")).any():
        return "Des règlements sont enregistrés sur cette facture : annulez-les d'abord."
    maj(d, "factures_fournisseurs", ffid, {"statut": "Annulée"})
    if not ff.at[ffid, "commande_id"]:
        dep = d["depenses"].copy()
        m = (dep["achat_ref"] == ffid) & (dep_statut(dep) == "Engagée")
        dep.loc[m, "statut"] = "Annulée"
        d["depenses"] = dep
    return ""


def regler_fournisseur(d: dict, fid: str, facture_id: str, montant: float, quand, mode: str, reference: str = "", chantier_id: str = "") -> str:
    """Règlement d'une facture (ou du solde d'ouverture si `facture_id` est vide).
    Il consomme d'abord l'engagement de dépense lié, puis enregistre la sortie de caisse : le coût du chantier ne change pas, il passe d'engagé à payé."""
    quand = pd.Timestamp(quand)
    fr = d["fournisseurs"].set_index("id")
    if fid not in fr.index:
        return "Fournisseur introuvable."
    if not montant or montant <= 0:
        return "Le montant doit être positif."
    if quand > pd.Timestamp(date.today()):
        return "La date du règlement ne peut pas être dans le futur."
    if mode not in MODES_REGLEMENT:
        return "Mode de règlement inconnu."
    refs: set = set()
    description = "Règlement du solde antérieur"
    if facture_id:
        sit = situation_factures_fournisseurs(d).set_index("id")
        if facture_id not in sit.index or sit.at[facture_id, "fournisseur_id"] != fid:
            return "Facture introuvable pour ce fournisseur."
        f = sit.loc[facture_id]
        if f["statut"] == "Annulée":
            return "Cette facture est annulée."
        if montant > float(f["reste"]) + 0.5:
            return f"Le montant dépasse le reste dû sur la facture ({fcfa(f['reste'])})."
        if quand < f["date_facture"]:
            return "Le règlement ne peut pas précéder la facture."
        refs = {f["commande_id"] or facture_id}
        chantier_id = f["chantier_id"]
        description = f"Règlement facture {f['reference']}"
    else:
        if montant > ouverture_restante(d, fid) + 0.5:
            return f"Le montant dépasse le solde antérieur restant ({fcfa(ouverture_restante(d, fid))})."
        if chantier_id and chantier_id not in set(d["chantiers"]["id"]):
            return "Projet introuvable."
    dep = d["depenses"].copy()
    restant, libere = float(montant), 0.0
    for i in dep[(dep["achat_ref"].isin(refs)) & (dep_statut(dep) == "Engagée")].sort_values("date").index if refs else []:
        if restant <= 0.005:
            break
        prise = min(float(dep.at[i, "montant"]), restant)
        dep.at[i, "montant"] = float(dep.at[i, "montant"]) - prise
        if dep.at[i, "montant"] <= 0.005:
            dep.at[i, "montant"] = 0.0
            dep.at[i, "statut"] = "Annulée"
        restant -= prise
        libere += prise
    d["depenses"] = dep
    rid = ajouter(d, "reglements_fournisseurs", "RF", {"fournisseur_id": fid, "facture_id": facture_id, "date": quand, "montant": montant, "mode": mode,
                                                       "reference": reference, "statut": "Enregistré", "engagement_libere": libere, "depense_id": ""})
    did = ajouter(d, "depenses", "DE", {"date": quand, "chantier_id": chantier_id, "categorie": "Matériaux" if chantier_id else "Frais généraux",
                                        "fournisseur": fr.at[fid, "nom"], "description": description, "montant": montant, "statut": "Payée",
                                        "date_paiement": quand, "achat_ref": rid})
    maj(d, "reglements_fournisseurs", rid, {"depense_id": did})
    return ""


def annuler_reglement(d: dict, rid: str) -> str:
    rg = d["reglements_fournisseurs"].set_index("id")
    if rid not in rg.index or rg.at[rid, "statut"] == "Annulé":
        return "Règlement introuvable ou déjà annulé."
    r = rg.loc[rid]
    dep = d["depenses"].copy()
    dep.loc[dep["achat_ref"] == rid, "statut"] = "Annulée"
    libere = float(r["engagement_libere"])
    if libere > 0.005 and r["facture_id"]:
        ff = d["factures_fournisseurs"].set_index("id")
        refs = {ff.at[r["facture_id"], "commande_id"] or r["facture_id"]} if r["facture_id"] in ff.index else set()
        cand = dep[dep["achat_ref"].isin(refs) & ((dep_statut(dep) == "Engagée") | ((dep["statut"] == "Annulée") & (dep["montant"] <= 0.005)))].sort_values("date")
        if len(cand):
            i = cand.index[0]
            dep.at[i, "montant"] = float(dep.at[i, "montant"]) + libere
            dep.at[i, "statut"] = "Engagée"
            d["depenses"] = dep
        else:
            d["depenses"] = dep
            fr = d["fournisseurs"].set_index("id")
            ajouter(d, "depenses", "DE", {"date": date.today(), "chantier_id": ff.at[r["facture_id"], "chantier_id"], "categorie": "Matériaux",
                                          "fournisseur": fr.at[r["fournisseur_id"], "nom"], "description": "Engagement rétabli (règlement annulé)",
                                          "montant": libere, "statut": "Engagée", "date_echeance": date.today() + timedelta(days=DELAI_ENGAGEMENT_JOURS),
                                          "achat_ref": list(refs)[0] if refs else ""})
    else:
        d["depenses"] = dep
    maj(d, "reglements_fournisseurs", rid, {"statut": "Annulé"})
    return ""


def commande_depuis_offre(d: dict, offre_id: str, par: str, quand=None) -> str:
    quand = pd.Timestamp(quand or date.today())
    of = d["offres_prix"].set_index("id")
    if offre_id not in of.index:
        return "Offre introuvable."
    o = of.loc[offre_id]
    dm = d["demandes_prix"].set_index("id")
    if o["demande_id"] not in dm.index or dm.at[o["demande_id"], "statut"] != "Ouverte":
        return "Cette demande de prix n'est plus ouverte."
    m = dm.loc[o["demande_id"]]
    cid = ajouter(d, "commandes", "CM", {"fournisseur_id": o["fournisseur_id"], "chantier_id": m["chantier_id"], "demande_id": o["demande_id"], "date": quand,
                                         "date_livraison": quand + pd.Timedelta(days=int(o["delai_jours"])), "statut": "Brouillon", "cree_par": par,
                                         "notes": "Créée depuis la demande de prix " + o["demande_id"]})
    ajouter(d, "lignes_commande", "LC", {"commande_id": cid, "materiau": m["materiau"], "unite": m["unite"], "quantite": m["quantite"], "prix_unitaire": o["prix_unitaire"]})
    maj(d, "demandes_prix", o["demande_id"], {"statut": "Attribuée"})
    for oid, row in of[of["demande_id"] == o["demande_id"]].iterrows():
        if row["statut"] != "Annulée":
            maj(d, "offres_prix", oid, {"statut": "Retenue" if oid == offre_id else "Rejetée"})
    return ""


# =============================================================================
# 4. DONNÉES DE DÉMONSTRATION (fictives, avec un signal réaliste)
# =============================================================================
def suivi_achats_demo(d: dict, auj: pd.Timestamp, rng) -> None:
    """Demandes de prix, commandes, réceptions, stock, factures et règlements fournisseurs fictifs, créés avec les vraies règles métier."""
    fr, mt, ch = d["fournisseurs"], d["materiaux"], d["chantiers"]
    actifs = fr[fr["statut"] == "Actif"]["id"].tolist()
    en_cours = ch[(ch["avancement"] > 0) & (ch["avancement"] < 100)]["id"].tolist()
    if not actifs or not en_cours:
        return
    n_fac = 0
    for k, chid in enumerate(en_cours[:8]):
        f = actifs[k % len(actifs)]
        mats = mt[mt["fournisseur_id"] == f].head(2)
        if mats.empty:
            continue
        quand = auj - pd.Timedelta(days=int(rng.integers(8, 60)))
        cid = ajouter(d, "commandes", "CM", {"fournisseur_id": f, "chantier_id": chid, "date": quand,
                                             "date_livraison": quand + pd.Timedelta(days=int(fr.set_index("id").at[f, "delai_jours"]) + 2),
                                             "statut": "Brouillon", "cree_par": "Ing. Kaboré"})
        for _, m in mats.iterrows():
            ajouter(d, "lignes_commande", "LC", {"commande_id": cid, "materiau": m["materiau"], "unite": m["unite"],
                                                 "quantite": max(1.0, float(round(m["quantite"] * float(rng.uniform(.15, .5))))), "prix_unitaire": m["prix_unitaire"]})
        if k == 6:   # une commande en attente de validation
            maj(d, "commandes", cid, {"statut": "Soumise"})
            continue
        if k == 7:   # un brouillon
            continue
        if valider_commande(d, cid, "Awa Ouédraogo", quand, forcer=True):
            continue
        recu_jour = None
        if rng.random() < .8:
            for _, lg in d["lignes_commande"][d["lignes_commande"]["commande_id"] == cid].iterrows():
                part = float(lg["quantite"]) if rng.random() < .65 else float(max(1, round(lg["quantite"] / 2)))
                recu_jour = min(auj, quand + pd.Timedelta(days=int(rng.integers(3, 12))))
                enregistrer_reception(d, lg["id"], part, recu_jour, "Tech. Zongo", "", direct=bool(rng.random() < .5))
        sc = situation_commandes(d).set_index("id").loc[cid]
        if recu_jour is not None and rng.random() < .7:
            n_fac += 1
            montant = float(sc["montant"] if sc["statut_reception"] == "Reçue" else sc["montant_recu"])
            if montant > 0 and not enregistrer_facture_fournisseur(d, f, cid, f"FAC-{n_fac:04d}", recu_jour, recu_jour + pd.Timedelta(days=30), montant):
                ffid = d["factures_fournisseurs"].iloc[-1]["id"]
                jour_reg = recu_jour + pd.Timedelta(days=int(rng.integers(5, 25)))
                if rng.random() < .55 and jour_reg <= auj:
                    regler_fournisseur(d, f, ffid, montant if rng.random() < .6 else round(montant / 2), jour_reg, str(rng.choice(MODES_REGLEMENT)))
    st_ = stock_actuel(d)
    for _, r in st_[st_["stock"] > 4].head(3).iterrows():
        sortie_stock(d, r["materiau"], r["unite"], float(max(1, round(r["stock"] * .3))), auj - pd.Timedelta(days=2), en_cours[0], "Tech. Zongo", "Sortie vers le chantier")
    # demandes de prix comparatives
    for materiau, unite, qte, offres in (("Ciment CPA 42.5", "sac (50 kg)", 300, [("FR-0001", 6250, 2), ("FR-0004", 6400, 3), ("FR-0005", 6600, 1)]),
                                         ("Fer à béton HA 12", "barre (12 m)", 100, [("FR-0002", 4000, 4), ("FR-0005", 4150, 3)])):
        did = ajouter(d, "demandes_prix", "DP", {"chantier_id": en_cours[-1], "materiau": materiau, "unite": unite, "quantite": qte,
                                                 "date": auj - pd.Timedelta(days=6), "date_limite": auj + pd.Timedelta(days=4), "statut": "Ouverte"})
        for f, pu, delai in offres:
            if f in set(fr["id"]):
                ajouter(d, "offres_prix", "OF", {"demande_id": did, "fournisseur_id": f, "prix_unitaire": pu, "delai_jours": delai,
                                                 "date_offre": auj - pd.Timedelta(days=3), "statut": "Reçue"})
    if len(d["offres_prix"]):
        commande_depuis_offre(d, d["offres_prix"].iloc[0]["id"], "Ing. Kaboré", auj - pd.Timedelta(days=1))


def suivi_portail_demo(d: dict, auj: pd.Timestamp) -> None:
    """Documents partagés avec le client et demandes d'information fictives."""
    doc = d["documents"].copy()
    doc.loc[doc["chantier_id"] != "", "visible_client"] = "oui"
    d["documents"] = doc
    signes = d["devis"][d["devis"]["statut"] == "Validé"]
    if signes.empty:
        return
    dv = signes.iloc[0]
    ajouter(d, "demandes_info", "DI", {"client_id": dv["client_id"], "devis_id": dv["id"], "date": auj - pd.Timedelta(days=9), "sujet": "Date de livraison",
                                       "message": "Pouvez-vous me confirmer la date prévue de livraison ?", "statut": "Répondue",
                                       "reponse": "Bonjour, la livraison est prévue à la date indiquée dans votre planning.", "date_reponse": auj - pd.Timedelta(days=8),
                                       "repondu_par": "Ing. Sanou"})
    ajouter(d, "demandes_info", "DI", {"client_id": dv["client_id"], "devis_id": dv["id"], "date": auj - pd.Timedelta(days=1), "sujet": "Visite du chantier",
                                       "message": "Serait-il possible de visiter le chantier samedi ?", "statut": "Nouvelle"})


def suivi_etudes_demo(d: dict, auj: pd.Timestamp) -> None:
    """Deux projets d'études (honoraires) et trois intervenants externes fictifs, avec leurs affectations."""
    cl = d["clients"]
    if cl.empty:
        return
    externes = [("Dr. Kiéma Salif", "Géotechnicien", "Bureau Géotech Faso", "Étude de sol"),
                ("Mme Zoungrana Aïcha", "Architecte", "Atelier Archi Plus", "Étude architecturale"),
                ("Ing. Bambara Paul", "Ingénieur sécurité incendie", "SécuriBat Conseil", "Sécurité incendie")]
    ids = [ajouter(d, "equipe", "EQ", {"nom": n, "poste": po, "telephone": "70 00 00 0%d" % i, "email": "", "specialite": po, "actif": "oui",
                                       "type": "Externe", "organisation": org}) for i, (n, po, org, _) in enumerate(externes)]
    modeles = [("Villa R+1 : études complètes", [("Étude architecturale", 1_200_000), ("Étude d'ingénierie", 900_000), ("Étude de sol", 350_000),
                                                 ("Frais de permis de construction", 250_000)], True, 70, 0),
               ("Immeuble de bureaux : sécurité incendie et efficacité énergétique", [("Sécurité incendie", 800_000), ("Efficacité énergétique", 600_000)], False, 25, 0)]
    for k, (objet, lignes, assujetti, jours_depuis, _) in enumerate(modeles):
        client = cl.iloc[(k + 3) % len(cl)]
        tva = float(PARAM["tva"]) if assujetti else 0.0
        hono, deb, cout, ht, ttc = calculer_honoraires(lignes, float(PARAM["frais_generaux"]), float(PARAM["marge"]), tva)
        debut = auj - pd.Timedelta(days=jours_depuis)
        fin = debut + pd.Timedelta(days=120)
        did = ajouter(d, "devis", "DV", {"client_id": client["id"], "date_devis": debut - pd.Timedelta(days=10), "objet": objet, "type_projet": "Études et honoraires",
                                         "materiaux": 0, "main_oeuvre": 0, "equipement": 0, "sous_traitance": 0,
                                         "frais_generaux_pct": float(PARAM["frais_generaux"]), "marge_pct": float(PARAM["marge"]), "tva_pct": tva,
                                         "cout_revient": cout, "prix_ht": ht, "prix_ttc": ttc, "statut": "Validé", "date_decision": debut - pd.Timedelta(days=3),
                                         "nature": "Études", "conditions_paiement": conditions_texte(50, 0), "conditions_date": debut - pd.Timedelta(days=3)})
        for prest, mt in lignes:
            ajouter(d, "honoraires", "HN", {"devis_id": did, "prestation": prest, "libelle": "", "montant": mt,
                                            "debours": "oui" if prest == PRESTATION_PERMIS else "non"})
        cid = ajouter(d, "chantiers", "CH", {"devis_id": did, "nom": objet, "localisation": client["ville"], "responsable": "Ing. Sanou", "date_debut": debut,
                                             "date_fin_prevue": fin, "avancement": 45 if k == 0 else 20, "nature": "Études"})
        for lib, mt, quand in echeancier_type(ttc, debut, fin, 50, 0):
            ajouter(d, "echeances", "EC", {"devis_id": did, "libelle": lib, "montant": mt, "date_echeance": quand})
        for i, ph in enumerate(PHASES_ETUDE):
            av = 100 if i < 2 else (50 if i == 2 else 0)
            ajouter(d, "phases", "PH", {"chantier_id": cid, "phase": ph, "ordre": i + 1, "date_debut": debut + pd.Timedelta(days=i * 18),
                                        "date_fin_prevue": debut + pd.Timedelta(days=i * 18 + 17), "avancement": av,
                                        "statut": "Terminée" if av >= 100 else ("En cours" if av > 0 else "À venir")})
        ajouter(d, "jalons", "JL", {"chantier_id": cid, "libelle": "Validation de l'avant-projet par le client", "date_prevue": debut + pd.Timedelta(days=50), "statut": "À venir"})
        ajouter(d, "avancements", "AV", {"chantier_id": cid, "date": auj, "avancement": 45 if k == 0 else 20})
        nom_ext = externes[k][0]
        ajouter(d, "taches", "TK", {"chantier_id": cid, "titre": "Livrer le rapport de la mission " + externes[k][3].lower(), "description": "À remettre au chef de projet.",
                                    "responsable": nom_ext, "priorite": "Normale", "statut": "En cours", "date_creation": debut, "date_echeance": auj + pd.Timedelta(days=10)})
        ajouter(d, "documents", "DC", {"chantier_id": cid, "titre": "Cahier des charges de l'étude", "categorie": "Étude", "date": debut, "fichier": "", "taille": 0,
                                       "auteur": "Ing. Sanou", "visible_client": "oui", "visible_externe": "oui"})
        ajouter(d, "documents", "DC", {"chantier_id": cid, "titre": "Offre de prix interne (confidentielle)", "categorie": "Contrat", "date": debut, "fichier": "", "taille": 0,
                                       "auteur": "Ing. Sanou", "visible_client": "non", "visible_externe": "non"})
        ajouter(d, "affectations", "AF", {"chantier_id": cid, "membre_id": ids[k], "fonction": externes[k][3], "date_debut": debut})
        if k == 0:
            ajouter(d, "affectations", "AF", {"chantier_id": cid, "membre_id": ids[1], "fonction": "Étude architecturale", "date_debut": debut})


def suivi_finance_demo(data: dict, auj: pd.Timestamp, rng) -> None:
    """Dates de paiement des dépenses, engagements non payés, numérotation des factures et solde de trésorerie initial."""
    for e in data["depenses"]:
        if not e.get("statut"):
            e["statut"] = "Payée"
        if e["statut"] == "Payée" and not e.get("date_paiement"):
            e["date_paiement"] = min(auj, pd.Timestamp(e["date"]) + timedelta(days=int(rng.integers(0, 15))))
    n_dep = len(data["depenses"])
    for c in data["chantiers"]:
        if c["avancement"] >= 100 or float(c["depenses"]) <= 0 or rng.random() < .35:
            continue
        for _ in range(int(rng.integers(1, 3))):
            n_dep += 1
            quand = auj - timedelta(days=int(rng.integers(2, 35)))
            data["depenses"].append({
                "id": f"DE-{n_dep:04d}", "date": quand, "chantier_id": c["id"], "categorie": str(rng.choice(["Matériaux", "Sous-traitance", "Équipement"])),
                "fournisseur": "", "description": "Commande à régler", "montant": round(float(c["depenses"]) * float(rng.uniform(.03, .08)), -3),
                "statut": "Engagée", "date_echeance": quand + timedelta(days=int(rng.integers(15, 45)))})
    par_an: dict = {}
    for f in sorted(data["factures"], key=lambda x: (x["date_emission"], x["id"])):
        an = pd.Timestamp(f["date_emission"]).year
        par_an[an] = par_an.get(an, 0) + 1
        f["numero"] = f"FA-{an}-{par_an[an]:04d}"
    data["parametres"].append({"id": "treso_solde_initial", "valeur": "15000000"})
    data["parametres"].append({"id": "treso_date_initiale", "valeur": f"{(auj - pd.DateOffset(months=12)).replace(day=1):%Y-%m-%d}"})


def suivi_demo(data: dict, auj: pd.Timestamp) -> None:
    """Phases, jalons, journal, situations, ordres de service, avenants, risques et réceptions fictifs (tirage indépendant)."""
    rng = np.random.default_rng(7)
    prix = {d["id"]: d["prix_ht"] for d in data["devis"]}
    poids = [.04, .06, .16, .22, .10, .18, .16, .08]
    noms_ph = ["Installation de chantier", "Terrassement", "Fondations", "Élévation", "Toiture", "Second œuvre", "Finitions", "Aménagements extérieurs"]
    travaux = ["Coulage de la dalle", "Ferraillage des poteaux", "Maçonnerie des élévations", "Pose de la charpente", "Enduits intérieurs",
               "Installation électrique", "Réception des matériaux", "Contrôle des essais de béton", "Pose des menuiseries"]
    n = {k: 0 for k in ("ph", "jl", "jc", "si", "os", "av", "rk", "rc")}
    pool_risques = [("Retard de livraison du ciment", "Approvisionnement"), ("Fortes pluies en saison hivernale", "Météo"),
                    ("Sol de fondation instable", "Technique"), ("Dépassement du budget main-d'œuvre", "Financier"),
                    ("Absence de permis de construire complet", "Administratif"), ("Accident sur échafaudage", "Sécurité")]
    for c in data["chantiers"]:
        cid, av, deb, fin = c["id"], float(c["avancement"]), pd.Timestamp(c["date_debut"]), pd.Timestamp(c["date_fin_prevue"])
        if deb > auj + timedelta(days=30):
            continue
        total = max((fin - deb).days, 1)
        cum = 0.0
        for i, (nom, w) in enumerate(zip(noms_ph, poids), 1):
            a, b = cum * 100, (cum + w) * 100
            cum += w
            part = float(np.clip((av - a) / (b - a) * 100, 0, 100)).__round__()
            n["ph"] += 1
            d1, d2 = deb + timedelta(days=int(a / 100 * total)), deb + timedelta(days=int(b / 100 * total))
            data["phases"].append({"id": f"PH-{n['ph']:04d}", "chantier_id": cid, "phase": nom, "ordre": i, "date_debut": d1, "date_fin_prevue": d2,
                                   "date_fin_reelle": d2 if part >= 100 and d2 <= auj else pd.NaT, "avancement": float(part),
                                   "statut": "Terminée" if part >= 100 else ("À venir" if part <= 0 else "En cours")})
        for libelle, pct in (("Démarrage des travaux", 0), ("Fin des fondations", 25), ("Hors d'eau (toiture posée)", 60), ("Fin des travaux", 100)):
            prevue = deb + timedelta(days=int(pct / 100 * total))
            atteint = av >= pct and prevue <= auj + timedelta(days=20)
            n["jl"] += 1
            data["jalons"].append({"id": f"JL-{n['jl']:04d}", "chantier_id": cid, "libelle": libelle, "date_prevue": prevue,
                                   "date_reelle": min(prevue + timedelta(days=int(rng.integers(-3, 12))), auj) if atteint else pd.NaT,
                                   "statut": "Atteint" if atteint else "À venir", "commentaire": ""})
        ht = float(prix.get(c["devis_id"], 0))
        for k in range(1, int(av // 25) + 1):
            n["si"] += 1
            exe = round(ht * .25, -3)
            dernier = k == int(av // 25)
            data["situations"].append({"id": f"SI-{n['si']:04d}", "chantier_id": cid, "numero": k, "date": min(deb + timedelta(days=int(k * total / 4)), auj),
                                       "libelle": f"Situation n°{k}", "montant_travaux": exe,
                                       "montant_valide": 0.0 if dernier and av < 100 and rng.random() < .4 else exe,
                                       "statut": "Soumise" if dernier and av < 100 and rng.random() < .4 else ("Validée" if dernier and av < 100 else "Payée")})
        if av < 100:
            for k in range(int(rng.integers(2, 5))):
                n["jc"] += 1
                data["journal_chantier"].append({"id": f"JC-{n['jc']:04d}", "chantier_id": cid, "date": auj - timedelta(days=int(k * 2 + rng.integers(0, 2))),
                                                 "meteo": str(rng.choice(METEO, p=[.5, .25, .15, .05, .05])), "effectif": float(rng.integers(6, 40)),
                                                 "travaux": str(rng.choice(travaux)), "incidents": "" if rng.random() < .8 else "Arrêt de 2 heures (panne de bétonnière)",
                                                 "auteur": c["responsable"]})
        if rng.random() < .3:
            n["os"] += 1
            data["ordres_service"].append({"id": f"OS-{n['os']:04d}", "chantier_id": cid, "numero": "OS-01", "date": min(deb + timedelta(days=15), auj),
                                           "objet": str(rng.choice(["Démarrage des travaux", "Modification du plan de ferraillage", "Arrêt temporaire (intempéries)"])),
                                           "description": "", "emis_par": "Cabinet", "statut": "Notifié"})
        if rng.random() < .2:
            n["av"] += 1
            data["avenants"].append({"id": f"AV-{n['av']:04d}", "chantier_id": cid, "numero": 1, "date": min(deb + timedelta(days=40), auj),
                                     "objet": "Travaux supplémentaires demandés par le client", "montant": round(ht * float(rng.uniform(.02, .08)), -3),
                                     "delai_jours": float(rng.integers(7, 30)), "statut": str(rng.choice(["Signé", "Proposé"], p=[.6, .4]))})
        if rng.random() < .35 and av < 100:
            lib, cat = pool_risques[int(rng.integers(0, len(pool_risques)))]
            n["rk"] += 1
            data["risques"].append({"id": f"RK-{n['rk']:04d}", "chantier_id": cid, "description": lib, "categorie": cat,
                                    "probabilite": float(rng.integers(2, 6)), "impact": float(rng.integers(2, 6)), "mesure": "Suivi hebdomadaire en réunion de chantier",
                                    "responsable": c["responsable"], "statut": "Ouvert", "date": auj - timedelta(days=int(rng.integers(1, 40)))})
        if av >= 100:
            n["rc"] += 1
            data["receptions"].append({"id": f"RC-{n['rc']:04d}", "chantier_id": cid, "type": "Réception provisoire", "date_prevue": fin,
                                       "date_reelle": c["date_fin_reelle"], "statut": str(rng.choice(["Réalisée sans réserve", "Réalisée avec réserves"], p=[.6, .4])),
                                       "reserves": "", "observations": ""})
            if data["receptions"][-1]["statut"] == "Réalisée avec réserves":
                data["receptions"][-1]["reserves"] = "Reprise de peinture et étanchéité d'une fenêtre"
        elif av >= 80:
            n["rc"] += 1
            data["receptions"].append({"id": f"RC-{n['rc']:04d}", "chantier_id": cid, "type": "Réception provisoire", "date_prevue": fin,
                                       "date_reelle": pd.NaT, "statut": "Planifiée", "reserves": "", "observations": ""})


def generer_demo() -> dict[str, pd.DataFrame]:
    rng = np.random.default_rng(42)
    auj = pd.Timestamp(date.today())
    data = {t: [] for t in SCHEMA}
    prenoms = ["Awa", "Issa", "Mariam", "Ousmane", "Fatimata", "Boureima", "Salif", "Aïcha",
               "Paul", "Clarisse", "Moussa", "Rasmata", "Adama", "Estelle", "Hamidou"]
    noms = ["Ouédraogo", "Sawadogo", "Kaboré", "Traoré", "Zongo", "Compaoré", "Ilboudo",
            "Sanou", "Barro", "Nikiéma", "Tapsoba", "Diallo"]
    villes = ["Ouagadougou", "Bobo-Dioulasso", "Koudougou", "Ouahigouya", "Banfora"]
    p_source = [.30, .14, .14, .10, .09, .11, .08, .04]
    effet_source = dict(zip(SOURCES, [1.3, -.5, -.8, .1, -.4, .3, .5, -.3]))

    for i in range(1, 71):
        type_c = str(rng.choice(TYPES_CLIENT, p=[.55, .2, .12, .07, .06]))
        nom = f"{rng.choice(prenoms)} {rng.choice(noms)}"
        if type_c != "Particulier":
            nom = f"{ {'Entreprise': 'Société', 'Promoteur immobilier': 'Immo', 'Administration': 'Mairie de', 'ONG': 'ONG'}[type_c]} {rng.choice(noms)} {i}"
        data["clients"].append({
            "id": f"CL-{i:04d}", "date_creation": auj - timedelta(days=int(rng.integers(400, 730))),
            "nom": nom, "type": type_c,
            "telephone": f"+226 7{rng.integers(0, 10)} {rng.integers(10, 99)} {rng.integers(10, 99)} {rng.integers(10, 99)}",
            "email": "", "ville": str(rng.choice(villes, p=[.6, .2, .08, .07, .05])),
            "source": str(rng.choice(SOURCES, p=p_source)), "notes": ""})

    base_cout = dict(zip(TYPES_PROJET, [18e6, 70e6, 45e6, 9e6, 2.5e6, 4e6]))
    jours = np.sort(rng.integers(0, 540, 170))[::-1]
    n_ch = n_ech = n_pai = n_dep = n_av = n_fa = 0
    for i, age in enumerate(jours, start=1):
        c = data["clients"][int(rng.integers(0, len(data["clients"])))]
        type_p = str(rng.choice(TYPES_PROJET, p=[.34, .1, .1, .18, .18, .1]))
        brut = base_cout[type_p] * float(rng.lognormal(0, .35))
        parts = np.array([.55, .28, .10, .07]) * brut
        marge = float(rng.integers(10, 36))
        mo = dict(zip(["materiaux", "main_oeuvre", "equipement", "sous_traitance"], parts.round(-3)))
        cout, ht, ttc = calculer_prix(**mo, frais_generaux_pct=8, marge_pct=marge, tva_pct=TVA_DEFAUT)
        d_devis = auj - timedelta(days=int(age))

        score = .25 + effet_source[c["source"]] - .10 * (marge - 22) + (.4 if type_p in ("Étude technique", "Suivi et contrôle") else 0)
        statut, d_dec, motif = "En attente", pd.NaT, ""
        if age > 45 or (age > 15 and rng.random() < .4):
            gagne = rng.random() < 1 / (1 + np.exp(-1.6 * score))
            statut = "Validé" if gagne else "Refusé"
            d_dec = min(auj, d_devis + timedelta(days=int(rng.integers(5, 40))))
            if not gagne:
                motif = str(rng.choice(MOTIFS_REFUS, p=[.38, .24, .1, .14, .1, .04]))
        did = f"DV-{i:04d}"
        data["devis"].append({"id": did, "client_id": c["id"], "date_devis": d_devis,
                              "objet": f"{type_p} - {c['ville']}", "type_projet": type_p, **mo,
                              "frais_generaux_pct": 8, "marge_pct": marge, "tva_pct": TVA_DEFAUT,
                              "cout_revient": cout, "prix_ht": ht, "prix_ttc": ttc,
                              "statut": statut, "date_decision": d_dec, "motif_refus": motif})
        if statut != "Validé":
            continue
        duree = int(rng.integers(60, 240))
        debut = d_dec + timedelta(days=int(rng.integers(5, 25)))
        fin = debut + timedelta(days=duree)
        ecoule = float(np.clip((auj - debut).days / duree, 0, 1.4))
        av = float(np.clip(ecoule * rng.uniform(.6, 1.15) * 100, 0, 100).round())
        if fin < auj - timedelta(days=60) or (fin < auj and rng.random() < .35):
            av = 100.0
        n_ch += 1
        data["chantiers"].append({
            "id": f"CH-{n_ch:04d}", "devis_id": did, "nom": f"{type_p} {c['nom']}",
            "localisation": c["ville"], "responsable": str(rng.choice(["Ing. Sanou", "Ing. Kaboré", "Ing. Traoré", "Tech. Zongo"])),
            "date_debut": debut, "date_fin_prevue": fin,
            "date_fin_reelle": min(auj, fin + timedelta(days=int(rng.integers(-10, 25)))) if av == 100 else pd.NaT,
            "avancement": av, "depenses": round(cout * av / 100 * float(rng.uniform(.9, 1.12)), -3),
            "observations": ""})
        ch_cur = data["chantiers"][-1]
        borne = ch_cur["date_fin_reelle"] if pd.notna(ch_cur["date_fin_reelle"]) else auj
        borne = max(min(borne, auj), debut)
        total_dep = float(ch_cur["depenses"])
        if total_dep > 0 and borne > debut:
            k_dep = int(rng.integers(4, 9))
            montants = (rng.dirichlet(np.ones(k_dep)) * total_dep).round(-3)
            montants[-1] += total_dep - montants.sum()
            for m_ in montants:
                n_dep += 1
                data["depenses"].append({
                    "id": f"DE-{n_dep:04d}", "date": debut + timedelta(days=int(rng.integers(0, (borne - debut).days + 1))),
                    "chantier_id": ch_cur["id"], "categorie": str(rng.choice(CATEGORIES_DEPENSE[:6], p=[.38, .27, .08, .15, .06, .06])),
                    "fournisseur": "", "description": "", "montant": float(m_), "statut": "Payée"})
        if borne > debut:
            pts = np.linspace(0, 1, 6)
            vals = np.maximum.accumulate(np.clip(av * pts * rng.uniform(.92, 1.08, 6), 0, 100))
            vals[-1] = av
            instants = [debut + timedelta(days=int(round(t_ * (borne - debut).days))) for t_ in pts]
        else:
            vals, instants = [av], [debut]
        for t_, v_ in zip(instants, vals):
            n_av += 1
            data["avancements"].append({"id": f"AV-{n_av:05d}", "chantier_id": ch_cur["id"], "date": t_, "avancement": float(round(v_))})
        for libelle, part, quand in echeancier_type(ttc, d_dec, fin):
            n_ech += 1
            data["echeances"].append({"id": f"EC-{n_ech:04d}", "devis_id": did, "libelle": libelle,
                                      "montant": part, "date_echeance": quand})
            fid = ""
            if quand <= auj + timedelta(days=10):  # facture émise 10 jours avant l'échéance (ou à la décision)
                emission = max(d_dec, quand - timedelta(days=10))
                if emission <= auj:
                    n_fa += 1
                    fid = f"FC-{n_fa:04d}"
                    ht_f = round(part / (1 + float(TVA_DEFAUT) / 100))
                    data["factures"].append({
                        "id": fid, "devis_id": did, "chantier_id": f"CH-{n_ch:04d}", "numero": "",
                        "type": "Acompte" if libelle == "Acompte" else ("Solde" if libelle.startswith("Solde") else "Intermédiaire"),
                        "date_emission": emission, "date_echeance": emission + timedelta(days=30), "montant_ht": float(ht_f),
                        "tva_pct": float(TVA_DEFAUT), "montant_ttc": float(part), "statut": "Émise", "echeance_id": f"EC-{n_ech:04d}", "notes": ""})
            if quand <= auj and rng.random() < (.97 if quand < auj - timedelta(days=90) else .7):
                n_pai += 1
                data["paiements"].append({
                    "id": f"PA-{n_pai:04d}", "devis_id": did,
                    "date_paiement": min(auj, max(quand + timedelta(days=int(rng.integers(0, 20))), data["factures"][-1]["date_emission"] if fid else quand)),
                    "montant": part, "mode": str(rng.choice(MODES_PAIEMENT)), "reference": "", "facture_id": fid})

    n = 0
    budgets = {"Facebook": 60000, "Site web": 25000, "Panneau de chantier": 40000, "WhatsApp": 10000}
    for m in range(18):
        for source, b in budgets.items():
            n += 1
            data["marketing"].append({"id": f"MK-{n:04d}", "date": auj - pd.DateOffset(months=m),
                                      "source": source, "montant": b, "description": "Budget mensuel"})
    for m in range(18):  # frais généraux du cabinet
        for desc, base_ in (("Salaires du personnel", 4_500_000), ("Loyer du bureau", 1_200_000), ("Transport et communication", 800_000)):
            n_dep += 1
            data["depenses"].append({"id": f"DE-{n_dep:04d}", "date": auj - pd.DateOffset(months=m), "chantier_id": "",
                                     "categorie": "Frais généraux", "fournisseur": "", "description": desc,
                                     "montant": round(base_ * float(rng.uniform(.92, 1.08)), -3), "statut": "Payée"})
    notes_ = ["Appel de suivi du devis", "Visite du terrain", "Demande de précisions sur le prix", "Rendez-vous au bureau",
              "Envoi des plans par WhatsApp", "Client satisfait, projet d'extension", "Relance pour l'acompte"]
    for i in range(1, 46):
        c = data["clients"][int(rng.integers(0, len(data["clients"])))]
        d_ = auj - timedelta(days=int(rng.integers(0, 120)))
        suite = d_ + timedelta(days=int(rng.integers(7, 40))) if rng.random() < .6 else pd.NaT
        data["interactions"].append({"id": f"IN-{i:04d}", "client_id": c["id"], "date": d_, "type": str(rng.choice(TYPES_INTERACTION)),
                                     "note": str(rng.choice(notes_)), "prochaine_action": suite})
    for i, (nom_, ident_, role_) in enumerate([("Awa Ouédraogo", "direction", "Administrateur"), ("Issa Kaboré", "gestion", "Gestionnaire"),
                                               ("Salif Traoré", "compta", "Comptable"), ("Stagiaire", "stagiaire", "Lecture seule")], 1):
        data["utilisateurs"].append({"id": f"US-{i:04d}", "nom": nom_, "identifiant": ident_, "role": role_, "mot_de_passe": "", "actif": "oui"})
    for i, (qui, quoi) in enumerate([("Awa Ouédraogo", "Connexion"), ("Issa Kaboré", "Devis DV-0170 créé"), ("Salif Traoré", "Paiement enregistré"),
                                     ("Issa Kaboré", "Chantier CH-0090 mis à jour"), ("Awa Ouédraogo", "Sauvegarde manuelle"),
                                     ("Salif Traoré", "Dépense enregistrée")], 1):
        data["journal"].append({"id": f"JN-{i:04d}", "date_heure": f"{(auj - timedelta(hours=7 * i)):%Y-%m-%d %H:%M:%S}", "utilisateur": qui, "action": quoi})
    ids_ch = [c["id"] for c in data["chantiers"]] or [""]
    for i, (nom_, poste, spec, tel) in enumerate([("Ing. Sanou", "Ingénieur", "Structures béton armé", "+226 70 11 22 33"),
                                                  ("Ing. Kaboré", "Ingénieur", "Bâtiment et VRD", "+226 70 44 55 66"),
                                                  ("Ing. Traoré", "Ingénieur", "Réhabilitation", "+226 76 11 00 22"),
                                                  ("Tech. Zongo", "Technicien", "Suivi de chantier", "+226 78 33 44 55"),
                                                  ("Salif Traoré", "Comptable", "Comptabilité", "+226 71 22 33 44")], 1):
        data["equipe"].append({"id": f"EQ-{i:04d}", "nom": nom_, "poste": poste, "telephone": tel,
                               "email": nom_.split()[-1].lower() + "@cabinet.bf", "specialite": spec, "actif": "oui"})
    modeles = ["Vérification ferraillage dalle", "Validation plan d'exécution", "Réception essais béton", "Commande ciment",
               "Visite de contrôle hebdomadaire", "Mise à jour du planning", "Relevé topographique", "Rédaction du PV de réception"]
    for i in range(1, 25):
        statut = str(rng.choice(STATUTS_TACHE, p=[.35, .35, .3]))
        data["taches"].append({"id": f"TK-{i:04d}", "chantier_id": ids_ch[int(rng.integers(0, len(ids_ch)))] if i % 6 else "",
                               "titre": modeles[i % len(modeles)], "description": "", "responsable": str(rng.choice(["Ing. Sanou", "Ing. Kaboré", "Ing. Traoré", "Tech. Zongo"])),
                               "priorite": str(rng.choice(PRIORITES, p=[.25, .55, .2])), "statut": statut,
                               "date_creation": auj - timedelta(days=int(rng.integers(1, 30))),
                               "date_echeance": auj + timedelta(days=int(rng.integers(-6, 25)))})
    catalogue = [("CIMFASO Distribution", "Ciment et béton", "Ouagadougou", 2, "Actif", 1250000,
                  [("Ciment CPA 42.5", "sac (50 kg)", 200, 6250), ("Gravier 15/25", "m3", 30, 18000)]),
                 ("Faso Métal Pro", "Ferraillage et acier", "Bobo-Dioulasso", 4, "Actif", 480000,
                  [("Fer à béton HA 12", "barre (12 m)", 120, 4000), ("Fer à béton HA 10", "barre (12 m)", 80, 2900)]),
                 ("Électro-Bât BF", "Électricité et plomberie", "Ouagadougou", 3, "Actif", 263000,
                  [("Câble rigide 3x2.5", "rouleau (100 m)", 5, 35000), ("Disjoncteur différentiel", "unité", 4, 22000)]),
                 ("Sahel Matériaux", "Ciment et béton", "Ouagadougou", 3, "En évaluation", 0,
                  [("Ciment CPA 42.5", "sac (50 kg)", 150, 6400), ("Sable lavé", "m3", 40, 9000)]),
                 ("BF Quincaillerie", "Quincaillerie générale", "Koudougou", 5, "Actif", 95000,
                  [("Clou 80 mm", "kg", 50, 1100), ("Fil d'attache", "rouleau", 30, 2500)]),
                 ("Carreaux du Faso", "Carrelage et finitions", "Ouagadougou", 6, "Suspendu", 0,
                  [("Carreau 40x40", "m2", 200, 5200)])]
    n_mt = 0
    for i, (nom_, spec, ville_, delai, statut, solde, mats) in enumerate(catalogue, 1):
        data["fournisseurs"].append({"id": f"FR-{i:04d}", "nom": nom_, "specialite": spec, "telephone": f"+226 25 3{i} 1{i} 2{i}",
                                     "email": f"contact@{nom_.split()[0].lower()}.bf", "ville": ville_, "delai_jours": delai,
                                     "statut": statut, "notes": "", "solde": solde, "solde_ouverture": solde})
        for mat, unite, qte, prix in mats:
            n_mt += 1
            data["materiaux"].append({"id": f"MT-{n_mt:04d}", "fournisseur_id": f"FR-{i:04d}", "materiau": mat, "unite": unite,
                                      "quantite": qte, "prix_unitaire": prix})
    for i, (titre, cat, jours) in enumerate([("Note de calcul BA R+2", "Plans & Calculs", 10), ("PV réception fondations", "Procès-verbaux", 4),
                                             ("Contrat type de maîtrise d'oeuvre", "Devis & Contrats", 30), ("Plan d'exécution villa", "Plans & Calculs", 18)], 1):
        data["documents"].append({"id": f"DOC-{i:04d}", "chantier_id": ids_ch[(i - 1) % len(ids_ch)] if i != 3 else "", "titre": titre, "categorie": cat,
                                  "date": auj - timedelta(days=jours), "fichier": "", "taille": 180000 * i, "auteur": "Ing. Sanou"})
    suivi_finance_demo(data, auj, rng)
    suivi_demo(data, auj)
    sortie = {t: normaliser(t, pd.DataFrame(v, columns=list(SCHEMA[t]))) for t, v in data.items()}
    recalculer_agregats(sortie)
    suivi_achats_demo(sortie, pd.Timestamp(auj), rng)
    suivi_portail_demo(sortie, pd.Timestamp(auj))
    suivi_etudes_demo(sortie, pd.Timestamp(auj))
    recalculer_agregats(sortie)
    return sortie


# =============================================================================
# 5. RÈGLES MÉTIER ET INDICATEURS
# =============================================================================
def liste_types_projet(dv: pd.DataFrame) -> list[str]:
    """Retourne les types de projet par défaut, ceux déjà présents dans les devis et ceux ajoutés."""
    st.session_state.setdefault("types_projet_ajoutes", [])
    resultat: list[str] = []
    vus: set[str] = set()
    for item in [*options_modalites(charger(), "type_projet"), *st.session_state["types_projet_ajoutes"]]:
        if item and cle_norm(item) not in vus:
            vus.add(cle_norm(item))
            resultat.append(item)
    return resultat


def calculer_prix(materiaux, main_oeuvre, equipement, sous_traitance,
                  frais_generaux_pct, marge_pct, tva_pct) -> tuple[float, float, float]:
    """Coût de revient, prix HT, prix TTC. La marge s'applique au coût de revient."""
    cout = (materiaux + main_oeuvre + equipement + sous_traitance) * (1 + frais_generaux_pct / 100)
    ht = cout * (1 + marge_pct / 100)
    return round(cout), round(ht), round(ht * (1 + tva_pct / 100))


def echeancier_type(ttc: float, debut, fin, acompte=40, inter=30):
    """Trois échéances : acompte, mi-parcours, réception. Le solde absorbe les arrondis."""
    debut, fin = pd.Timestamp(debut), pd.Timestamp(fin)
    a, b = round(ttc * acompte / 100), round(ttc * inter / 100)
    lignes = [("Acompte", a, debut), ("Situation intermédiaire", b, debut + (fin - debut) / 2),
              ("Solde à la réception", round(ttc) - a - b, fin)]
    return [(l, m, d.normalize()) for l, m, d in lignes if m > 0]


def situation_paiements(data: dict) -> pd.DataFrame:
    """Une ligne par contrat : encaissé, reste à payer, montant échu impayé, jours de retard."""
    auj = pd.Timestamp(date.today())
    contrats = data["devis"][data["devis"]["statut"] == "Validé"]
    noms = data["clients"].set_index("id")[["nom", "telephone"]]
    paye = data["paiements"].groupby("devis_id")["montant"].sum()
    lignes = []
    for _, d in contrats.iterrows():
        regle = float(paye.get(d["id"], 0))
        ech = data["echeances"][data["echeances"]["devis_id"] == d["id"]].sort_values("date_echeance")
        passees = ech[ech["date_echeance"] < auj]
        impaye = max(0.0, passees["montant"].sum() - regle)
        jours = 0
        if impaye > 0.5:  # date de la plus ancienne échéance non couverte
            premiere = passees[passees["montant"].cumsum() > regle + 0.5]["date_echeance"].iloc[0]
            jours = (auj - premiere).days
        client = noms.loc[d["client_id"]] if d["client_id"] in noms.index else {"nom": "?", "telephone": ""}
        lignes.append({"devis_id": d["id"], "client": client["nom"], "telephone": client["telephone"],
                       "objet": d["objet"], "montant_ttc": d["prix_ttc"], "encaisse": regle,
                       "reste": max(0.0, d["prix_ttc"] - regle), "echu_impaye": impaye,
                       "jours_retard": jours})
    cols = ["devis_id", "client", "telephone", "objet", "montant_ttc", "encaisse", "reste",
            "echu_impaye", "jours_retard"]
    return pd.DataFrame(lignes, columns=cols)


def suivi_chantiers(data: dict) -> pd.DataFrame:
    """Ajoute à chaque chantier son avancement théorique, son retard et son état."""
    auj = pd.Timestamp(date.today())
    ch = data["chantiers"].copy()
    if ch.empty:
        return ch.assign(theorique=[], jours_retard=[], etat=[])
    duree = (ch["date_fin_prevue"] - ch["date_debut"]).dt.days.clip(lower=1)
    ch["theorique"] = (((auj - ch["date_debut"]).dt.days / duree) * 100).clip(0, 100).round()
    fini = ch["avancement"] >= 100
    ch["jours_retard"] = np.where(~fini, (auj - ch["date_fin_prevue"]).dt.days.clip(lower=0), 0)
    ch["etat"] = np.select(
        [fini, ch["jours_retard"] > 0, ch["theorique"] - ch["avancement"] > 20, ch["date_debut"] > auj],
        ["Terminé", "En retard", "À risque", "À venir"], default="Dans les délais")
    return ch


def performance(devis: pd.DataFrame, clients: pd.DataFrame, colonne: str) -> pd.DataFrame:
    """Taux de conversion et chiffre d'affaires par source, type de client ou de projet."""
    d = devis.merge(clients[["id", "type", "source"]].rename(columns={"id": "client_id", "type": "type_client"}),
                    on="client_id", how="left")
    d["gagne"] = d["statut"] == "Validé"
    d["decide"] = d["statut"] != "En attente"
    d["ca"] = d["prix_ht"].where(d["gagne"], 0)
    d["marge"] = (d["prix_ht"] - d["cout_revient"]).where(d["gagne"], 0)
    g = d.groupby(colonne).agg(devis=("id", "count"), decides=("decide", "sum"),
                               signes=("gagne", "sum"), ca_ht=("ca", "sum"), marge=("marge", "sum"))
    g["conversion"] = (g["signes"] / g["decides"].replace(0, np.nan) * 100).round(1)
    return g.sort_values("ca_ht", ascending=False).reset_index()


def segmenter_clients(data: dict) -> pd.DataFrame:
    """Segmentation RFM (récence, fréquence, montant) par règles lisibles."""
    signes = data["devis"][data["devis"]["statut"] == "Validé"]
    if signes.empty:
        return pd.DataFrame()
    r = signes.groupby("client_id").agg(dernier=("date_decision", "max"), contrats=("id", "count"),
                                        montant=("prix_ht", "sum"))
    r["recence_j"] = (pd.Timestamp(date.today()) - r["dernier"]).dt.days
    seuil = r["montant"].quantile(.75)
    r["segment"] = np.select(
        [(r["montant"] >= seuil) & (r["recence_j"] <= 365), r["contrats"] >= 2, r["recence_j"] > 270],
        ["Grand compte", "Fidèle", "À relancer"], default="Standard")
    r = r.join(data["clients"].set_index("id")[["nom", "telephone", "source"]])
    return r.sort_values("montant", ascending=False).reset_index(drop=True)


@st.cache_data(show_spinner="Entraînement du modèle...")
def scorer_devis(devis: pd.DataFrame, clients: pd.DataFrame):
    """Régression logistique : probabilité de signature des devis en attente.

    Renvoie (scores, auc, message). Sans assez d'historique, aucun score n'est produit.
    """
    from sklearn.compose import ColumnTransformer
    from sklearn.linear_model import LogisticRegression
    from sklearn.model_selection import StratifiedKFold, cross_val_score
    from sklearn.pipeline import make_pipeline
    from sklearn.preprocessing import OneHotEncoder, StandardScaler

    d = devis.merge(clients[["id", "type", "source"]].rename(columns={"id": "client_id", "type": "type_client"}),
                    on="client_id", how="left").fillna({"type_client": "?", "source": "?"})
    d["log_montant"] = np.log1p(d["prix_ht"])
    histo = d[d["statut"] != "En attente"]
    attente = d[d["statut"] == "En attente"]
    y = (histo["statut"] == "Validé").astype(int)
    if len(histo) < 40 or min(y.sum(), len(y) - y.sum()) < 10:
        return None, None, "Il faut au moins 40 devis tranchés, dont 10 signés et 10 refusés."

    categories, nombres = ["source", "type_client", "type_projet"], ["log_montant", "marge_pct"]
    modele = make_pipeline(
        ColumnTransformer([("cat", OneHotEncoder(handle_unknown="ignore"), categories),
                           ("num", StandardScaler(), nombres)]),
        LogisticRegression(C=0.5, max_iter=1000))
    cv = StratifiedKFold(5, shuffle=True, random_state=0)
    auc = float(cross_val_score(modele, histo[categories + nombres], y, cv=cv, scoring="roc_auc").mean())
    if auc < 0.60:
        return None, auc, "Le modèle ne fait pas assez mieux que le hasard : ses scores sont masqués."
    if attente.empty:
        return None, auc, "Aucun devis en attente à scorer."
    modele.fit(histo[categories + nombres], y)
    scores = attente[["id", "objet", "source", "prix_ht", "date_devis"]].copy()
    scores["probabilite"] = (modele.predict_proba(attente[categories + nombres])[:, 1] * 100).round()
    scores["valeur_attendue"] = scores["prix_ht"] * scores["probabilite"] / 100
    return scores.sort_values("valeur_attendue", ascending=False), auc, ""


# =============================================================================
# 5 bis. SÉCURITÉ, ALERTES, FINANCE ET PRÉVISIONS (calculs)
# =============================================================================
def hacher(mdp: str, sel: str | None = None) -> str:
    """Mot de passe -> 'sel$empreinte' (PBKDF2). Le mot de passe n'est jamais stocké en clair."""
    sel = sel or secrets.token_hex(8)
    return f"{sel}${hashlib.pbkdf2_hmac('sha256', mdp.encode(), sel.encode(), 200_000).hex()}"


def verifier(mdp: str, stocke: str) -> bool:
    sel, _, empreinte = str(stocke).partition("$")
    return bool(empreinte) and hmac.compare_digest(hacher(mdp, sel), str(stocke))


def utilisateur_courant() -> dict:
    if est_demo():
        return {"nom": "Utilisateur démo", "identifiant": "demo",
                "role": st.session_state.get("role_demo", "Administrateur")}
    return st.session_state.get("user") or {"nom": "", "identifiant": "", "role": "Lecture seule"}


def ecriture_autorisee(tables) -> bool:
    permis = ROLES.get(utilisateur_courant()["role"], ROLES["Lecture seule"])["ecriture"]
    return permis is None or set(tables) <= (permis | {"journal"})


def controle_mot_de_passe(mdp: str, confirmation: str) -> str:
    if len(mdp) < 8:
        return "Le mot de passe doit contenir au moins 8 caractères."
    if mdp != confirmation:
        return "Les deux mots de passe ne sont pas identiques."
    return ""


# =============================================================================
# SÉCURITÉ : permissions par opération, jetons e-mail, verrouillage, sessions, MFA, conservation des données
# Principe : chaque contrôle est fait CÔTÉ SERVEUR, au moment de l'opération. Masquer une page ou un bouton n'est qu'un confort.
# =============================================================================
TOUS = {"anonyme", "*"}
PERMISSIONS: dict[str, set] = {
    # comptes (avant ou pendant la connexion)
    "compte.connexion": TOUS, "compte.jeton": TOUS, "compte.verification": TOUS, "compte.reinitialisation": TOUS,
    "compte.mfa": TOUS, "compte.inscription": {"anonyme"}, "compte.premier_admin": {"anonyme"},
    "compte.mot_de_passe": {"*"}, "compte.session": {"*"},
    # opérations métier sensibles
    "referentiel.modalite": {"Administrateur", "Gestionnaire", "Chef de projet", "Comptable"},
    "tresorerie.parametrer": {"Administrateur", "Comptable"},
    "factures.emettre": {"Administrateur", "Gestionnaire", "Comptable"},
    "factures.annuler": {"Administrateur", "Gestionnaire", "Comptable"},
    "achats.valider": {"Administrateur", "Gestionnaire"},
    "achats.regler": {"Administrateur", "Gestionnaire", "Comptable"},
    # administration
    "systeme.sauvegarder": {"Administrateur"}, "systeme.restaurer": {"Administrateur"},
    "utilisateurs.gerer": {"Administrateur"}, "securite.administrer": {"Administrateur"},
    "donnees.exporter": {"Administrateur"}, "donnees.anonymiser": {"Administrateur"}, "donnees.purger": {"Administrateur"},
    # portail client : uniquement le rôle Client, et chaque opération re-vérifie qu'il s'agit de SON dossier
    "portail.notifications": {"Client"}, "portail.decider": {"Client"}, "portail.demander": {"Client"},
    "portail.fiche_creer": {"Client"}, "portail.fiche_modifier": {"Client"}, "portail.fiche_supprimer": {"Client"},
    # projets : conditions de paiement négociées (administrateur), rapport complet, équipes externes
    "projet.conditions_paiement": {"Administrateur"},
    "projet.rapport": {"Administrateur", "Gestionnaire", "Chef de projet", "Comptable"},
    "equipe.affecter": {"Administrateur", "Gestionnaire", "Chef de projet"},
}
MAX_ECHECS = 5            # échecs consécutifs avant verrouillage de 15 minutes
MAX_ECHECS_JOUR = 10      # échecs consécutifs sur 24 h avant verrouillage d'une heure
DUREE_JETON_MIN = 15
MAX_ESSAIS_JETON = 5
MAX_DEMANDES_JETON = 3    # par heure, par identifiant et par objet
DELAI_ETAPE_S = 600       # temps laissé pour finir une étape de connexion (code e-mail, MFA)


def est_connecte() -> bool:
    return est_demo() or bool(utilisateur_courant().get("identifiant"))


def autorise(permission: str) -> bool:
    spec = PERMISSIONS.get(permission)
    if spec is None:  # permission inconnue : refus par défaut
        return False
    if not est_connecte():
        return "anonyme" in spec
    return "*" in spec or utilisateur_courant()["role"] in spec


def exiger(permission: str) -> None:
    """Arrête l'opération si le rôle courant n'a pas la permission nommée."""
    if not autorise(permission):
        st.error("Vous n'avez pas le droit d'effectuer cette opération.")
        st.stop()


def garder_page(fn, url: str):
    """Contrôle d'accès à la page elle-même (en plus du menu) : une URL saisie à la main ne contourne rien."""
    @functools.wraps(fn)
    def page():
        moi = utilisateur_courant()
        if not est_connecte() or url not in ROLES.get(moi["role"], ROLES["Lecture seule"])["pages"]:
            st.error("Accès refusé : votre rôle ne permet pas d'ouvrir cette page.")
            return
        fn()
    return page


# ---------------------------------------------------------------- configuration
def config_securite() -> dict:
    cfg = lire_secret("securite")
    try:
        cfg = {k: cfg[k] for k in cfg}
    except Exception:
        cfg = {}

    def entier(cle_, defaut, mini, maxi):
        try:
            return max(mini, min(maxi, int(cfg.get(cle_, defaut))))
        except (TypeError, ValueError):
            return defaut
    roles = cfg.get("mfa_roles", ["Administrateur"])
    roles = [r for r in (roles if isinstance(roles, (list, tuple)) else [roles]) if r in ROLES]
    return {"inactivite_min": entier("inactivite_min", 30, 1, 1440), "duree_max_h": entier("duree_max_h", 12, 1, 168),
            "mfa_roles": roles, "verification_email": str(cfg.get("verification_email", True)).lower() not in ("false", "0", "non", "no")}


def maintenant_iso(delta: timedelta | None = None) -> str:
    return f"{datetime.now() + (delta or timedelta(0)):%Y-%m-%d %H:%M:%S}"


def lire_iso(valeur) -> datetime | None:
    try:
        return datetime.strptime(str(valeur), "%Y-%m-%d %H:%M:%S")
    except ValueError:
        return None


def cle_ident(brut) -> str:
    return re.sub(r"[\x00-\x1f\x7f]", "", str(brut or "")).strip().lower()[:80]


def masquer_email(adresse: str) -> str:
    nom, _, domaine = str(adresse).partition("@")
    return (nom[:1] + "***@" + domaine) if domaine else "votre adresse e-mail"


def adresse_du_compte(ligne) -> str:
    adresse = str(ligne.get("email") or "").strip().lower()
    if not adresse and "@" in str(ligne.get("identifiant", "")):
        adresse = str(ligne["identifiant"]).strip().lower()
    return adresse if re.fullmatch(r"[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+", adresse) else ""


# ---------------------------------------------------------------- chiffrement des secrets MFA
def _sous_cle(nom: bytes) -> bytes | None:
    brute = lire_secret("cle_chiffrement")
    return hmac.new(hashlib.sha256(str(brute).encode()).digest(), nom, "sha256").digest() if brute else None


def chiffrer(texte: str) -> str:
    """Chiffre un secret (flux HMAC-SHA256 + authentification). Sans clé_chiffrement dans les secrets, le texte est stocké tel quel."""
    ke, km = _sous_cle(b"enc"), _sous_cle(b"mac")
    if not ke:
        return "clair:" + texte
    nonce, brut = secrets.token_bytes(12), texte.encode()
    flux = b"".join(hmac.new(ke, nonce + i.to_bytes(4, "big"), "sha256").digest() for i in range(len(brut) // 32 + 1))[:len(brut)]
    ct = bytes(a ^ b for a, b in zip(brut, flux))
    return "v1:" + (nonce + ct + hmac.new(km, nonce + ct, "sha256").digest()[:16]).hex()


def dechiffrer(stocke: str) -> str:
    stocke = str(stocke or "")
    if stocke.startswith("clair:"):
        return stocke[6:]
    ke, km = _sous_cle(b"enc"), _sous_cle(b"mac")
    if not (stocke.startswith("v1:") and ke):
        return ""
    try:
        brut = bytes.fromhex(stocke[3:])
    except ValueError:
        return ""
    nonce, ct, tag = brut[:12], brut[12:-16], brut[-16:]
    if not hmac.compare_digest(tag, hmac.new(km, nonce + ct, "sha256").digest()[:16]):
        return ""
    flux = b"".join(hmac.new(ke, nonce + i.to_bytes(4, "big"), "sha256").digest() for i in range(len(ct) // 32 + 1))[:len(ct)]
    return bytes(a ^ b for a, b in zip(ct, flux)).decode(errors="ignore")


# ---------------------------------------------------------------- TOTP (RFC 6238, sans dépendance externe)
def totp(secret_b32: str, pas: int, chiffres: int = 6) -> str:
    cle_ = base64.b32decode(secret_b32 + "=" * (-len(secret_b32) % 8))
    h = hmac.new(cle_, struct.pack(">Q", pas), "sha1").digest()
    o = h[-1] & 15
    return f"{(struct.unpack('>I', h[o:o + 4])[0] & 0x7FFFFFFF) % 10 ** chiffres:0{chiffres}d}"


def totp_verifier(secret_b32: str, saisie: str, dernier_pas: int = 0, maintenant: float | None = None) -> int | None:
    """Renvoie le pas validé (tolérance ±30 s) ou None. Un pas déjà utilisé est refusé : un code ne sert qu'une fois."""
    code = re.sub(r"\D", "", str(saisie))
    if len(code) != 6:
        return None
    centre = int((maintenant if maintenant is not None else time.time()) // 30)
    for p in (centre - 1, centre, centre + 1):
        if p > dernier_pas and hmac.compare_digest(totp(secret_b32, p), code):
            return p
    return None


def nouveau_secret_totp() -> str:
    return base64.b32encode(secrets.token_bytes(20)).decode()


def uri_totp(secret_b32: str, ident: str) -> str:
    emetteur = "PILOT-CABINET"
    return f"otpauth://totp/{urllib.parse.quote(emetteur)}:{urllib.parse.quote(ident)}?secret={secret_b32}&issuer={urllib.parse.quote(emetteur)}"


def codes_de_secours(n: int = 8) -> list[str]:
    return [f"{secrets.token_hex(2)}-{secrets.token_hex(2)}" for _ in range(n)]


# ---------------------------------------------------------------- journal de connexion et verrouillage persistant
def noter(d: dict, ident: str, succes: bool, evenement: str) -> None:
    ajouter(d, "connexions", "CX", {"identifiant": ident, "date_heure": maintenant_iso(), "succes": "oui" if succes else "non", "evenement": evenement})


def secondes_verrou(d: dict, ident: str) -> int:
    """Secondes restantes avant la fin du verrouillage de cet identifiant (existant ou non, pour ne rien révéler). Persistant."""
    c = d["connexions"]
    c = c[c["identifiant"] == ident]
    if c.empty:
        return 0
    reussis = c[c["succes"] == "oui"]["date_heure"]
    depuis = reussis.max() if len(reussis) else ""
    echecs = c[(c["succes"] == "non") & (c["date_heure"] > depuis)]
    dates = sorted(x for x in (lire_iso(v) for v in echecs["date_heure"]) if x)
    maintenant, fin = datetime.now(), None
    recents = [x for x in dates if x >= maintenant - timedelta(minutes=15)]
    if len(recents) >= MAX_ECHECS:
        fin = recents[-1] + timedelta(minutes=15)
    jour = [x for x in dates if x >= maintenant - timedelta(hours=24)]
    if len(jour) >= MAX_ECHECS_JOUR:
        f2 = jour[-1] + timedelta(hours=1)
        fin = max(fin, f2) if fin else f2
    return max(0, int((fin - maintenant).total_seconds())) if fin else 0


def texte_attente(secondes: int) -> str:
    minutes = max(1, -(-secondes // 60))
    return f"Trop de tentatives. Compte temporairement verrouillé : réessayez dans {minutes} minute{'s' if minutes > 1 else ''}."


_FAUX_HASH: list[str] = []


def tenter_connexion(ident_brut: str, mdp: str) -> dict:
    """Vérifie identifiant et mot de passe, journalise l'échec et applique le verrouillage. Même réponse si le compte n'existe pas."""
    ident = cle_ident(ident_brut)
    res: dict = {"etat": "echec"}
    if not _FAUX_HASH:
        _FAUX_HASH.append(hacher("inexistant", "0000000000000000"))

    def op(d):
        reste = secondes_verrou(d, ident)
        if reste:
            res.update(etat="verrou", reste=reste)
            return []
        u = d["utilisateurs"]
        ligne = u[u["identifiant"] == ident] if ident else u.iloc[0:0]
        stocke = ligne.iloc[0]["mot_de_passe"] if len(ligne) else _FAUX_HASH[0]
        bon = verifier(mdp, stocke)  # le calcul est fait même pour un compte inconnu : durée identique
        if len(ligne) and bon and ligne.iloc[0]["actif"] == "oui":
            res.update(etat="ok", ligne=ligne.iloc[0].to_dict())
            return []
        noter(d, ident, False, "connexion")
        return ["connexions"]
    modifier(op, ignorer_droits=True, permission="compte.connexion", journaliser=False)
    if res["etat"] == "echec":
        time.sleep(1.0)  # ralentit les essais automatisés
    return res


def finaliser_connexion(ligne: dict) -> None:
    """Dernière étape (mot de passe, e-mail et MFA validés) : ouvre la session et journalise."""
    ident = ligne["identifiant"]
    st.session_state.user = {"nom": ligne["nom"], "identifiant": ident, "role": ligne["role"],
                             "debut": time.time(), "derniere": time.time(), "session_v": int(ligne.get("session_v") or 0),
                             "membre_id": str(ligne.get("membre_id") or "")}
    for k in ("auth_attente", "message_session"):
        st.session_state.pop(k, None)

    def op(d):
        noter(d, ident, True, "connexion")
        ajouter(d, "journal", "JN", {"date_heure": maintenant_iso(), "utilisateur": ligne["nom"], "action": "Connexion"})
        return ["connexions", "journal"] + purger_technique(d)
    modifier(op, ignorer_droits=True, permission="compte.connexion", journaliser=False)


# ---------------------------------------------------------------- jetons à usage unique (vérification d'e-mail, réinitialisation)
def emettre_jeton(ident: str, objet: str) -> tuple[str, str]:
    """Crée un code à 6 chiffres (haché, valable 15 min, 5 essais, usage unique). Renvoie (code, raison du refus)."""
    res: dict = {}

    def op(d):
        j = d["jetons"]
        mien = j[(j["identifiant"] == ident) & (j["objet"] == objet)]
        if len(mien[mien["cree"] >= maintenant_iso(-timedelta(hours=1))]) >= MAX_DEMANDES_JETON:
            res["raison"] = "limite"
            return []
        for jid in mien[mien["utilise"] == ""]["id"]:
            maj(d, "jetons", jid, {"utilise": "remplace"})  # un seul code actif à la fois
        code = f"{secrets.randbelow(10 ** 6):06d}"
        ajouter(d, "jetons", "JT", {"identifiant": ident, "objet": objet, "code_hash": hacher(code), "cree": maintenant_iso(),
                                    "expire": maintenant_iso(timedelta(minutes=DUREE_JETON_MIN)), "tentatives": 0, "utilise": ""})
        res["code"] = code
        return ["jetons"]
    modifier(op, ignorer_droits=True, permission="compte.jeton", journaliser=False)
    return res.get("code", ""), res.get("raison", "")


def consommer_jeton(ident: str, objet: str, saisie: str) -> tuple[bool, str]:
    """Valide un code : expiré, déjà utilisé ou trop d'essais -> refus. Les échecs comptent dans le verrouillage persistant."""
    res: dict = {"ok": False, "msg": "Code invalide ou expiré."}
    code = re.sub(r"\D", "", str(saisie))

    def op(d):
        reste = secondes_verrou(d, ident)
        if reste:
            res["msg"] = texte_attente(reste)
            return []
        j = d["jetons"]
        actifs = j[(j["identifiant"] == ident) & (j["objet"] == objet) & (j["utilise"] == "") & (j["expire"] >= maintenant_iso())]
        if actifs.empty or len(code) != 6:
            noter(d, ident, False, objet)
            return ["connexions"]
        t = actifs.iloc[-1]
        essais = float(t["tentatives"]) + 1
        if verifier(code, t["code_hash"]):
            maj(d, "jetons", t["id"], {"tentatives": essais, "utilise": maintenant_iso()})
            res.update(ok=True, msg="")
            return ["jetons"]
        maj(d, "jetons", t["id"], {"tentatives": essais, "utilise": "bloque" if essais >= MAX_ESSAIS_JETON else ""})
        noter(d, ident, False, objet)
        return ["jetons", "connexions"]
    modifier(op, ignorer_droits=True, permission="compte.jeton", journaliser=False)
    return res["ok"], res["msg"]


def envoyer_code(ligne: dict, objet: str) -> str:
    """Génère un code et l'envoie à l'adresse du compte. Renvoie '' si envoyé, sinon la raison (jamais montrée telle quelle à l'inconnu)."""
    adresse = adresse_du_compte(ligne)
    if not adresse:
        return "sans_adresse"
    if not config_smtp():
        return "smtp"
    code, raison = emettre_jeton(ligne["identifiant"], objet)
    if not code:
        return raison or "limite"
    titre = {"verification": "Vérification de votre adresse e-mail", "reinitialisation": "Réinitialisation de votre mot de passe"}[objet]
    texte = (f"{titre}\n\nVotre code : {code}\n\nIl est valable {DUREE_JETON_MIN} minutes et ne peut servir qu'une fois.\n"
             f"Si vous n'êtes pas à l'origine de cette demande, ignorez ce message : rien n'a été modifié.\n\n{CABINET['nom']}")
    corps = (f'<div style="font-family:Arial,sans-serif;max-width:480px"><h2 style="color:#0b5ed7">{html.escape(titre)}</h2>'
             f'<p style="font-size:30px;letter-spacing:6px"><b>{code}</b></p><p>Valable {DUREE_JETON_MIN} minutes, usage unique.<br>'
             f"Si vous n'êtes pas à l'origine de cette demande, ignorez ce message.</p></div>")
    ok, _ = envoyer_email(f"{CABINET['nom']} : {titre.lower()}", texte, corps, destinataire=adresse)
    return "" if ok else "envoi"


def prevenir_changement_mdp(ligne: dict) -> None:
    adresse = adresse_du_compte(ligne)
    if adresse and config_smtp():
        envoyer_email(f"{CABINET['nom']} : mot de passe modifié",
                      "Le mot de passe de votre compte vient d'être modifié. Si ce n'est pas vous, contactez immédiatement le cabinet.", destinataire=adresse)


# ---------------------------------------------------------------- authentification multifacteur
def mfa_requis(ligne: dict) -> bool:
    return ligne["role"] in config_securite()["mfa_roles"] or ligne.get("mfa_actif") == "oui"


def _etape_en_cours(ident: str, etapes: tuple) -> bool:
    a = st.session_state.get("auth_attente") or {}
    return a.get("identifiant") == ident and a.get("etape") in etapes


def activer_mfa(ident: str, secret: str, saisie: str) -> tuple[bool, list[str]]:
    """Confirme l'inscription de l'application d'authentification. Renvoie (ok, codes de secours à noter une seule fois)."""
    res: dict = {"ok": False, "codes": []}
    connecte = utilisateur_courant().get("identifiant") == ident

    def op(d):
        u = d["utilisateurs"]
        ligne = u[u["identifiant"] == ident]
        if ligne.empty or ligne.iloc[0]["mfa_actif"] == "oui" or not (connecte or _etape_en_cours(ident, ("mfa_inscription",))):
            return []
        if secondes_verrou(d, ident):
            return []
        pas = totp_verifier(secret, saisie)
        if pas is None:
            noter(d, ident, False, "mfa")
            return ["connexions"]
        codes = codes_de_secours()
        maj(d, "utilisateurs", ligne.iloc[0]["id"], {"mfa_actif": "oui", "mfa_secret": chiffrer(secret), "mfa_pas": pas,
                                                      "mfa_codes": "|".join(hacher(c) for c in codes)})
        res.update(ok=True, codes=codes)
        return ["utilisateurs"]
    modifier(op, ignorer_droits=True, permission="compte.mfa", journaliser=False)
    return res["ok"], res["codes"]


def verifier_mfa(ident: str, saisie: str) -> tuple[bool, str]:
    """Code de l'application (une seule fois par pas de 30 s) ou code de secours (à usage unique). Les échecs verrouillent le compte."""
    res: dict = {"ok": False, "msg": "Code incorrect."}

    def op(d):
        if not _etape_en_cours(ident, ("mfa_verif",)):
            return []
        reste = secondes_verrou(d, ident)
        if reste:
            res["msg"] = texte_attente(reste)
            return []
        u = d["utilisateurs"]
        ligne = u[u["identifiant"] == ident]
        if ligne.empty or ligne.iloc[0]["mfa_actif"] != "oui":
            return []
        l = ligne.iloc[0]
        secret = dechiffrer(l["mfa_secret"])
        pas = totp_verifier(secret, saisie, int(l["mfa_pas"])) if secret else None
        if pas is not None:
            maj(d, "utilisateurs", l["id"], {"mfa_pas": pas})
            res.update(ok=True, msg="")
            return ["utilisateurs"]
        brut = re.sub(r"[^0-9a-f]", "", str(saisie).lower())
        if len(brut) == 8:
            propre = f"{brut[:4]}-{brut[4:]}"
            restants = [h for h in str(l["mfa_codes"]).split("|") if h]
            for h in restants:
                if verifier(propre, h):
                    maj(d, "utilisateurs", l["id"], {"mfa_codes": "|".join(x for x in restants if x != h)})
                    res.update(ok=True, msg="")
                    return ["utilisateurs"]
        noter(d, ident, False, "mfa")
        return ["connexions"]
    modifier(op, ignorer_droits=True, permission="compte.mfa", journaliser=False)
    if not res["ok"]:
        time.sleep(0.8)
    return res["ok"], res["msg"]


# ---------------------------------------------------------------- sessions
def fermer_session(message: str = "") -> None:
    for k in ("user", "auth_attente", "_vue_prec", "_vue_cour", "_alerte", "inscriptions"):
        st.session_state.pop(k, None)
    if message:
        st.session_state["message_session"] = message
    st.rerun()


def valider_session(data: dict) -> None:
    """À chaque exécution : expiration (inactivité, durée maximale), compte toujours actif, version de session, rôle à jour."""
    if est_demo():
        return
    u = st.session_state.get("user")
    if not u:
        return
    cfg, maintenant = config_securite(), time.time()
    if maintenant - u.get("derniere", maintenant) > cfg["inactivite_min"] * 60:
        fermer_session(f"Session fermée après {cfg['inactivite_min']} minutes d'inactivité. Reconnectez-vous.")
    if maintenant - u.get("debut", maintenant) > cfg["duree_max_h"] * 3600:
        fermer_session("Durée maximale de session atteinte. Reconnectez-vous.")
    us = data["utilisateurs"]
    ligne = us[us["identifiant"] == u["identifiant"]]
    if ligne.empty or ligne.iloc[0]["actif"] != "oui" or ligne.iloc[0]["role"] not in ROLES or int(ligne.iloc[0]["session_v"]) != u.get("session_v", 0):
        fermer_session("Votre session a été fermée (compte modifié, désactivé ou déconnexion demandée). Reconnectez-vous.")
    l = ligne.iloc[0]
    st.session_state.user = {**u, "nom": l["nom"], "role": l["role"], "derniere": maintenant, "membre_id": str(l["membre_id"])}  # un changement de rôle est immédiat


def reviser_session(d: dict, uid: str) -> None:
    """Invalide toutes les sessions ouvertes d'un compte."""
    u = d["utilisateurs"]
    maj(d, "utilisateurs", uid, {"session_v": float(u.loc[u["id"] == uid, "session_v"].iloc[0]) + 1})


# ---------------------------------------------------------------- conservation et suppression des données personnelles
RETENTION_DEFAUT = {"ret_prospects_mois": 36, "ret_journal_mois": 24, "ret_connexions_jours": 90}


def param_retention(d: dict, cle_: str) -> int:
    p = d["parametres"]
    p = p[p["id"] == cle_]
    try:
        return max(1, int(float(p.iloc[0]["valeur"]))) if len(p) else RETENTION_DEFAUT[cle_]
    except ValueError:
        return RETENTION_DEFAUT[cle_]


def purger_technique(d: dict, forcer: bool = False) -> list[str]:
    """Supprime les traces techniques périmées (connexions, jetons, vieux journal). Une fois par jour. Ne touche à aucune donnée métier."""
    aujourd = f"{date.today():%Y-%m-%d}"
    p = d["parametres"]
    if not forcer and len(p[(p["id"] == "derniere_purge") & (p["valeur"] == aujourd)]):
        return []
    touchees = ["parametres"]
    lim = maintenant_iso(-timedelta(days=param_retention(d, "ret_connexions_jours")))
    if (d["connexions"]["date_heure"] < lim).any():
        d["connexions"] = d["connexions"][d["connexions"]["date_heure"] >= lim].reset_index(drop=True)
        touchees.append("connexions")
    lim_j = maintenant_iso(-timedelta(days=7))
    if (d["jetons"]["cree"] < lim_j).any():
        d["jetons"] = d["jetons"][d["jetons"]["cree"] >= lim_j].reset_index(drop=True)
        touchees.append("jetons")
    lim_jn = maintenant_iso(-timedelta(days=30 * param_retention(d, "ret_journal_mois")))
    if (d["journal"]["date_heure"] < lim_jn).any():
        d["journal"] = d["journal"][d["journal"]["date_heure"] >= lim_jn].reset_index(drop=True)
        touchees.append("journal")
    enregistrer_parametres(d, {"derniere_purge": aujourd})
    return touchees


def prospects_inactifs(d: dict, mois: int) -> pd.DataFrame:
    """Fiches sans devis ni échange depuis `mois` mois (hors fiches déjà anonymisées) : candidates à l'anonymisation."""
    cl = d["clients"]
    limite = pd.Timestamp(date.today()) - pd.DateOffset(months=mois)
    lignes = []
    for _, c in cl[cl["anonymise_le"] == ""].iterrows():
        if (d["devis"]["client_id"] == c["id"]).any():
            continue  # engagement contractuel : conservé selon les obligations comptables
        dates = [c["date_creation"]] + list(d["interactions"].loc[d["interactions"]["client_id"] == c["id"], "date"]) \
            + list(d["demandes_info"].loc[d["demandes_info"]["client_id"] == c["id"], "date"])
        derniere = max((x for x in dates if pd.notna(x)), default=pd.NaT)
        if pd.notna(derniere) and derniere < limite:
            lignes.append({"id": c["id"], "nom": c["nom"], "derniere_activite": derniere.strftime("%d/%m/%Y")})
    return pd.DataFrame(lignes, columns=["id", "nom", "derniere_activite"])


def anonymiser_client(d: dict, cid: str) -> list[str]:
    """Efface les données personnelles d'un client (nom, contacts, notes, compte, messages) ; les pièces comptables restent, sans identité."""
    cl = d["clients"]
    ligne = cl[cl["id"] == cid]
    if ligne.empty:
        raise ValueError("Client introuvable.")
    maj(d, "clients", cid, {"nom": f"Client anonymisé {cid}", "telephone": "", "email": "", "ville": "", "notes": "", "message": "",
                            "anonymise_le": f"{date.today():%Y-%m-%d}"})
    u = d["utilisateurs"]
    comptes = u[(u["client_id"] == cid) & (u["role"] == "Client")]
    identifiants = set(comptes["identifiant"]) | {cle_ident(ligne.iloc[0]["email"])}
    d["utilisateurs"] = u[~u["id"].isin(comptes["id"])].reset_index(drop=True)
    d["jetons"] = d["jetons"][~d["jetons"]["identifiant"].isin(identifiants)].reset_index(drop=True)
    d["connexions"] = d["connexions"][~d["connexions"]["identifiant"].isin(identifiants)].reset_index(drop=True)
    for t, champs in (("demandes_info", ("sujet", "message", "reponse")), ("interactions", ("note",)), ("decisions_devis", ("commentaire",))):
        df = d[t].copy()
        masque = df["client_id"] == cid
        for champ in champs:
            df.loc[masque, champ] = "" if t != "demandes_info" or champ != "sujet" else "[supprimé]"
        d[t] = df
    return ["clients", "utilisateurs", "jetons", "connexions", "demandes_info", "interactions", "decisions_devis"]


def donnees_client(d: dict, cid: str) -> dict:
    """Toutes les données rattachées à un client (droit d'accès), sans empreinte de mot de passe ni secret."""
    exiger("donnees.exporter")
    out: dict = {}
    cl = d["clients"][d["clients"]["id"] == cid]
    out["clients"] = serialiser("clients", cl)
    u = d["utilisateurs"]
    out["compte"] = u.loc[(u["client_id"] == cid) & (u["role"] == "Client"), ["nom", "identifiant", "email", "email_verifie", "consentement_le"]]
    dv = d["devis"][d["devis"]["client_id"] == cid]
    out["devis"] = serialiser("devis", dv)
    ch = d["chantiers"][d["chantiers"]["devis_id"].isin(dv["id"])]
    out["chantiers"] = serialiser("chantiers", ch)
    out["factures"] = serialiser("factures", d["factures"][d["factures"]["devis_id"].isin(dv["id"])])
    for t in ("interactions", "demandes_info", "decisions_devis"):
        out[t] = serialiser(t, d[t][d[t]["client_id"] == cid])
    return out


def donnees_client_json(d: dict, cid: str) -> bytes:
    contenu = {t: json.loads(df.to_json(orient="records", force_ascii=False)) for t, df in donnees_client(d, cid).items()}
    return json.dumps({"client": cid, "extrait_le": f"{datetime.now():%Y-%m-%d %H:%M}", "donnees": contenu}, ensure_ascii=False, indent=2).encode()




def variation(actuel: float, precedent: float) -> float | None:
    if precedent == 0:
        return None
    return (actuel - precedent) / abs(precedent) * 100


def serie_mensuelle(df: pd.DataFrame, col_date: str, mois, col_val: str | None = None) -> pd.Series:
    if df.empty:
        return pd.Series(0.0, index=mois)
    g = df.groupby(df[col_date].dt.to_period("M"))
    s = g[col_val].sum() if col_val else g.size()
    return s.reindex(mois, fill_value=0).astype(float)


def chantiers_actifs_a(ch: pd.DataFrame, jour: pd.Timestamp) -> pd.DataFrame:
    return ch[(ch["date_debut"] <= jour) & (ch["date_fin_reelle"].isna() | (ch["date_fin_reelle"] > jour))]


def avancement_a(hist: pd.DataFrame, ids, jour: pd.Timestamp) -> pd.Series:
    h = hist[(hist["date"] <= jour) & hist["chantier_id"].isin(list(ids))].sort_values("date")
    return h.groupby("chantier_id")["avancement"].last()


def echeances_ouvertes(data: dict) -> pd.DataFrame:
    """Échéances non soldées : les paiements couvrent d'abord les échéances les plus anciennes."""
    paye = data["paiements"].groupby("devis_id")["montant"].sum()
    lignes = []
    for did, ech in data["echeances"].groupby("devis_id"):
        regle = float(paye.get(did, 0))
        for _, e in ech.sort_values("date_echeance").iterrows():
            couvert = min(regle, e["montant"])
            regle -= couvert
            if e["montant"] - couvert > 0.5:
                lignes.append({"devis_id": did, "libelle": e["libelle"], "date_echeance": e["date_echeance"],
                               "restant": e["montant"] - couvert})
    return pd.DataFrame(lignes, columns=["devis_id", "libelle", "date_echeance", "restant"])


TRANCHES_AGE = ["0-30 jours", "31-60 jours", "61-90 jours", "Plus de 90 jours"]


def creances_agees(data: dict) -> pd.DataFrame:
    """Échéances dépassées et impayées, classées par ancienneté."""
    auj = pd.Timestamp(date.today())
    eo = echeances_ouvertes(data)
    eo = eo[eo["date_echeance"] < auj].copy()
    if eo.empty:
        return eo.assign(jours=[], tranche=[], client="", telephone="", objet="")
    eo["jours"] = (auj - eo["date_echeance"]).dt.days
    eo["tranche"] = pd.cut(eo["jours"], [-1, 30, 60, 90, 10**6], labels=TRANCHES_AGE).astype(str)
    dv = data["devis"].set_index("id")
    cl = data["clients"].set_index("id")
    eo["objet"] = eo["devis_id"].map(dv["objet"])
    cid = eo["devis_id"].map(dv["client_id"])
    eo["client"] = cid.map(cl["nom"]).fillna("?")
    eo["telephone"] = cid.map(cl["telephone"]).fillna("")
    return eo


# ---- Contrats, factures, trésorerie, budgets ---------------------------------------------------
def contrats_revises(data: dict) -> pd.DataFrame:
    """Par devis : contrat HT/TTC initial et révisé (avenants signés inclus, TVA du devis)."""
    dv = data["devis"].set_index("id")
    out = pd.DataFrame({"ht_initial": dv["prix_ht"].astype(float), "ttc_initial": dv["prix_ttc"].astype(float)})
    out["avenants_ht"] = 0.0
    av = data["avenants"]
    av = av[av["statut"] == "Signé"]
    if len(av) and not data["chantiers"].empty:
        lien = data["chantiers"].set_index("id")["devis_id"]
        ht = av.assign(devis_id=av["chantier_id"].map(lien)).groupby("devis_id")["montant"].sum()
        out["avenants_ht"] = ht.reindex(out.index).fillna(0.0)
    out["ht_revise"] = out["ht_initial"] + out["avenants_ht"]
    out["ttc_revise"] = out["ttc_initial"] + out["avenants_ht"] * (1 + dv["tva_pct"].astype(float) / 100)
    return out


def type_facture_depuis(libelle: str) -> str:
    texte = str(libelle).lower()
    if texte.startswith("acompte"):
        return "Acompte"
    if texte.startswith("solde"):
        return "Solde"
    return "Intermédiaire"


COLS_FACTURE_CALCULEES = ["paye", "reste", "statut_paiement", "jours_retard", "client", "objet"]


def situation_factures(data: dict) -> pd.DataFrame:
    """Chaque facture avec ce qui est payé, le reste dû et son statut de paiement.

    Un paiement rattaché à une facture la règle directement (dans la limite de son montant). Les autres
    paiements (non rattachés, ou excédent) règlent d'abord les factures les plus anciennes du même contrat."""
    f = data["factures"].copy()
    cols = list(data["factures"].columns) + COLS_FACTURE_CALCULEES
    if f.empty:
        return pd.DataFrame(columns=cols)
    auj = pd.Timestamp(date.today())
    f = f.sort_values(["date_emission", "numero", "id"]).reset_index(drop=True)
    f["paye"] = 0.0
    pai = data["paiements"]
    actives = f[f["statut"] != "Annulée"]
    for did, sub in actives.groupby("devis_id"):
        p = pai[pai["devis_id"] == did]
        lies = p[p["facture_id"].isin(sub["id"])].groupby("facture_id")["montant"].sum()
        pool = float(p[~p["facture_id"].isin(sub["id"])]["montant"].sum())
        for i, row in sub.iterrows():
            recu = float(lies.get(row["id"], 0.0))
            direct = min(recu, float(row["montant_ttc"]))
            pool += recu - direct
            f.at[i, "paye"] = direct
        for i, row in sub.iterrows():
            manque = float(row["montant_ttc"]) - f.at[i, "paye"]
            if manque > 0 and pool > 0:
                part = min(manque, pool)
                f.at[i, "paye"] += part
                pool -= part
    f["reste"] = (f["montant_ttc"] - f["paye"]).clip(lower=0.0)
    f.loc[f["statut"] == "Annulée", ["paye", "reste"]] = 0.0

    def etat(r) -> str:
        if r["statut"] == "Annulée":
            return "Annulée"
        if r["reste"] <= 0.5:
            return "Payée"
        if pd.notna(r["date_echeance"]) and r["date_echeance"] < auj:
            return "En retard"
        return "Partielle" if r["paye"] > 0.5 else "À payer"

    f["statut_paiement"] = f.apply(etat, axis=1)
    f["jours_retard"] = np.where(f["statut_paiement"] == "En retard", (auj - f["date_echeance"]).dt.days, 0).astype(int)
    dv = data["devis"].set_index("id")
    f["objet"] = f["devis_id"].map(dv["objet"]).fillna("")
    f["client"] = f["devis_id"].map(dv["client_id"]).map(data["clients"].set_index("id")["nom"]).fillna("?")
    return f[cols]


def reste_a_facturer(data: dict) -> pd.Series:
    """Par contrat signé : contrat TTC révisé moins les factures non annulées (jamais négatif)."""
    cr = contrats_revises(data)
    signes = data["devis"][data["devis"]["statut"] == "Validé"]["id"]
    f = data["factures"]
    fact = f[f["statut"] != "Annulée"].groupby("devis_id")["montant_ttc"].sum()
    return (cr.loc[cr.index.isin(signes), "ttc_revise"] - fact.reindex(cr.index[cr.index.isin(signes)]).fillna(0.0)).clip(lower=0.0)


def echeances_a_facturer(data: dict) -> pd.DataFrame:
    """Échéances des contrats signés qui n'ont pas encore de facture active."""
    ech = data["echeances"]
    signes = set(data["devis"][data["devis"]["statut"] == "Validé"]["id"])
    f = data["factures"]
    deja = set(f[f["statut"] != "Annulée"]["echeance_id"])
    out = ech[ech["devis_id"].isin(signes) & ~ech["id"].isin(deja)].copy()
    return out.sort_values("date_echeance")


def controler_facture(data: dict, devis_id: str, montant_ttc: float, quand, echeance_fac, echeance_id: str = "") -> str:
    """Message d'erreur (vide si la facture est valable)."""
    dv = data["devis"].set_index("id")
    if devis_id not in dv.index or dv.at[devis_id, "statut"] != "Validé":
        return "Seul un contrat signé peut être facturé."
    if not montant_ttc or montant_ttc <= 0:
        return "Le montant de la facture doit être positif."
    quand, echeance_fac = pd.Timestamp(quand), pd.Timestamp(echeance_fac)
    if quand > pd.Timestamp(date.today()):
        return "La date d'émission ne peut pas être dans le futur."
    dec = dv.at[devis_id, "date_decision"]
    if pd.notna(dec) and quand < dec:
        return f"La facture ne peut pas précéder la signature du contrat ({dec:%d/%m/%Y})."
    if echeance_fac < quand:
        return "L'échéance de paiement ne peut pas précéder la date d'émission."
    f = data["factures"]
    actives = f[(f["statut"] != "Annulée")]
    if echeance_id and echeance_id in set(actives["echeance_id"]):
        return "Cette échéance a déjà été facturée."
    reste = float(reste_a_facturer(data).get(devis_id, 0.0))
    if montant_ttc > reste + 0.5:
        return f"Le montant dépasse le reste à facturer de ce contrat ({fcfa(reste)})."
    return ""


def numero_facture(data: dict, quand) -> str:
    """Numérotation continue par année (FA-AAAA-NNNN). Les factures annulées gardent leur numéro : aucun n'est réutilisé."""
    an = pd.Timestamp(quand).year
    nums = data["factures"]["numero"].str.extract(rf"^FA-{an}-(\d+)$")[0].dropna().astype(int)
    return f"FA-{an}-{(int(nums.max()) + 1 if len(nums) else 1):04d}"


def emettre_facture(d: dict, devis_id: str, type_: str, quand, echeance_fac, montant_ttc: float, echeance_id: str = "", notes: str = "") -> str:
    dv = d["devis"].set_index("id")
    tva = float(dv.at[devis_id, "tva_pct"])
    lien = d["chantiers"][d["chantiers"]["devis_id"] == devis_id]["id"]
    ht = round(montant_ttc / (1 + tva / 100))
    return ajouter(d, "factures", "FC", {
        "devis_id": devis_id, "chantier_id": lien.iloc[0] if len(lien) else "", "numero": numero_facture(d, quand), "type": type_,
        "date_emission": quand, "date_echeance": echeance_fac, "montant_ht": ht, "tva_pct": tva, "montant_ttc": montant_ttc,
        "statut": "Émise", "echeance_id": echeance_id, "notes": notes})


def cycle_financier(data: dict) -> dict:
    """Les sept notions distinctes de la comptabilité de gestion (montants TTC pour les flux clients)."""
    auj = pd.Timestamp(date.today())
    dv = data["devis"][data["devis"]["statut"] == "Validé"]
    cr = contrats_revises(data)
    ch = data["chantiers"]
    demarres = set(ch[ch["date_debut"].notna() & (ch["date_debut"] <= auj)]["devis_id"])
    sf = situation_factures(data)
    actives = sf[sf["statut"] != "Annulée"]
    dd = depenses_detail(data)
    return {
        "devis_signe": float(dv["prix_ttc"].sum()),
        "contrat_engage": float(cr.loc[cr.index.isin(dv["id"]) & cr.index.isin(demarres), "ttc_revise"].sum()),
        "facture_emise": float(actives["montant_ttc"].sum()),
        "encaissement": float(data["paiements"]["montant"].sum()),
        "creance_restante": float(actives["reste"].sum()),
        "reste_a_facturer": float(reste_a_facturer(data).sum()),
        "depense_engagee": float(dd[dd["statut"] == "Engagée"]["montant"].sum()),
        "depense_payee": float(dd[dd["statut"] == "Payée"]["montant"].sum()),
    }


def treso_parametres(data: dict) -> tuple[float, pd.Timestamp]:
    """Solde de trésorerie initial et sa date (par défaut : 0 au début du mois d'il y a 12 mois)."""
    auj = pd.Timestamp(date.today())
    p = data["parametres"].set_index("id")["valeur"] if not data["parametres"].empty else pd.Series(dtype=str)
    try:
        solde = float(str(p.get("treso_solde_initial", "0")).replace(",", ".").replace(" ", "") or 0)
    except ValueError:
        solde = 0.0
    d0 = pd.to_datetime(p.get("treso_date_initiale", ""), errors="coerce")
    if pd.isna(d0):
        d0 = (auj - pd.DateOffset(months=12)).replace(day=1)
    return solde, min(pd.Timestamp(d0).normalize(), auj)


def tresorerie_mensuelle(data: dict) -> pd.DataFrame:
    """Entrées (paiements clients), sorties (dépenses payées), solde de début et de fin de chaque mois depuis le solde initial."""
    auj = pd.Timestamp(date.today())
    solde0, d0 = treso_parametres(data)
    mois = pd.period_range(d0.to_period("M"), auj.to_period("M"), freq="M")
    pai = data["paiements"]
    pai = pai[pai["date_paiement"] >= d0]
    sor = depenses_caisse(data)
    sor = sor[sor["date"] >= d0]
    out = pd.DataFrame({"entrees": serie_mensuelle(pai, "date_paiement", mois, "montant"),
                        "sorties": serie_mensuelle(sor, "date", mois, "montant")})
    out["net"] = out["entrees"] - out["sorties"]
    out["solde_fin"] = solde0 + out["net"].cumsum()
    out["solde_debut"] = out["solde_fin"] - out["net"]
    return out


def prevision_tresorerie(data: dict, horizon: int = 6) -> dict:
    """Projection mensuelle du solde : entrées = échéances restant dues ; sorties = rythme des 3 derniers mois
    ou engagements connus si plus élevés. Le besoin de financement est le creux du solde projeté (s'il est négatif)."""
    auj = pd.Timestamp(date.today())
    hist = tresorerie_mensuelle(data)
    solde_actuel = float(hist["solde_fin"].iloc[-1])
    mois = pd.period_range(auj.to_period("M"), periods=horizon, freq="M")
    entrees = pd.Series(0.0, index=mois)
    eo = echeances_ouvertes(data)
    if not eo.empty:
        m = eo["date_echeance"].dt.to_period("M").clip(lower=mois[0])
        entrees = eo.assign(mois=m).groupby("mois")["restant"].sum().reindex(mois, fill_value=0.0).astype(float)
    recents = pd.period_range(end=auj.to_period("M") - 1, periods=3, freq="M")
    caisse = depenses_caisse(data)
    rythme = float(serie_mensuelle(caisse, "date", recents, "montant").mean()) if len(recents) else 0.0
    dd = depenses_detail(data)
    eng = dd[dd["statut"] == "Engagée"].copy()
    echeance_eng = eng["date_echeance"].where(eng["date_echeance"].notna(), eng["date"] + pd.Timedelta(days=30))
    eng_mois = (eng.assign(mois=echeance_eng.dt.to_period("M").clip(lower=mois[0])).groupby("mois")["montant"].sum()
                .reindex(mois, fill_value=0.0).astype(float)) if len(eng) else pd.Series(0.0, index=mois)
    deja = float(hist["sorties"].iloc[-1])
    base = pd.Series(rythme, index=mois)
    base.iloc[0] = max(rythme - deja, 0.0)  # le mois en cours est déjà en partie réalisé
    sorties = pd.concat([base, eng_mois], axis=1).max(axis=1)
    out = pd.DataFrame({"entrees": entrees, "sorties": sorties})
    out["net"] = out["entrees"] - out["sorties"]
    out["solde"] = solde_actuel + out["net"].cumsum()
    creux = float(out["solde"].min())
    negatifs = out[out["solde"] < 0]
    return {"table": out, "solde_actuel": solde_actuel, "besoin": max(0.0, -creux),
            "premier_mois_negatif": negatifs.index[0] if len(negatifs) else None, "rythme": rythme, "engagements": float(eng["montant"].sum())}


def budgets_chantiers(data: dict) -> pd.DataFrame:
    """Budget initial et révisé, réalisé, engagements non payés, reste à engager et écart budgétaire de chaque chantier."""
    ch = suivi_chantiers(data)
    cols = ["id", "nom", "responsable", "devis_id", "avancement", "etat", "budget_initial", "budget_revise", "payees", "engagees",
            "reste_a_engager", "ecart_budget", "conso"]
    if ch.empty:
        return pd.DataFrame(columns=cols)
    dv = data["devis"].set_index("id")
    cr = contrats_revises(data)
    dd = depenses_detail(data)
    r = ch[["id", "nom", "responsable", "devis_id", "avancement", "etat"]].copy()
    r["budget_initial"] = r["devis_id"].map(dv["cout_revient"]).fillna(0.0).astype(float)
    prix = r["devis_id"].map(dv["prix_ht"]).fillna(0.0).astype(float)
    ratio = np.where(prix > 0, r["budget_initial"] / prix.replace(0, np.nan), 1.0)
    ratio = np.nan_to_num(ratio, nan=1.0)
    av_ht = r["devis_id"].map(cr["avenants_ht"]).fillna(0.0).astype(float)
    r["budget_revise"] = (r["budget_initial"] + av_ht * ratio).clip(lower=0.0)
    r["payees"] = r["id"].map(dd[dd["statut"] == "Payée"].groupby("chantier_id")["montant"].sum()).fillna(0.0).astype(float)
    r["engagees"] = r["id"].map(dd[dd["statut"] == "Engagée"].groupby("chantier_id")["montant"].sum()).fillna(0.0).astype(float)
    r["reste_a_engager"] = (r["budget_revise"] - r["payees"] - r["engagees"]).clip(lower=0.0)
    r["ecart_budget"] = r["budget_revise"] - r["payees"] - r["engagees"]  # négatif = dépassement
    r["conso"] = np.where(r["budget_revise"] > 0, (r["payees"] + r["engagees"]) / r["budget_revise"].replace(0, np.nan) * 100, 0.0)
    return r[cols].reset_index(drop=True)


def finance_mensuelle(data: dict, mois) -> pd.DataFrame:
    enc = serie_mensuelle(data["paiements"], "date_paiement", mois, "montant")
    dep = serie_mensuelle(depenses_caisse(data), "date", mois, "montant")
    out = pd.DataFrame({"encaisse": enc, "depenses": dep})
    out["solde"] = out["encaisse"] - out["depenses"]
    out["cumul"] = out["solde"].cumsum()
    return out


def rentabilite_chantiers(data: dict) -> pd.DataFrame:
    """Budget, coûts réels constatés, revenus réalisés, marge réelle et marge estimée à terminaison par chantier.

    - coûts prévus : budget révisé (coût de revient du devis + avenants signés) ;
    - coûts réels constatés : dépenses payées + engagées, issues des seules écritures de dépenses ;
    - revenus HT réalisés : contrat HT révisé x avancement ;
    - marge réelle = revenus HT réalisés - coûts réels (définitive quand le chantier est terminé) ;
    - coût final estimé : dépenses / avancement si le chantier est assez avancé (>= 10 %), sinon le plus grand du budget et des dépenses."""
    bc = budgets_chantiers(data)
    cols = ["id", "nom", "responsable", "avancement", "depenses", "etat", "devis_id", "prix_ht", "contrat_ht", "budget_initial", "budget",
            "payees", "engagees", "conso", "ecart", "marge_prevue", "revenus_realises", "marge_reelle", "cout_final_estime",
            "marge_estimee", "marge_estimee_pct", "facture_ht"]
    if bc.empty:
        return pd.DataFrame(columns=cols)
    cr = contrats_revises(data)
    r = bc[["id", "nom", "responsable", "avancement", "etat", "devis_id", "budget_initial", "payees", "engagees"]].copy()
    r["budget"] = bc["budget_revise"].values
    r["depenses"] = r["payees"] + r["engagees"]
    r["prix_ht"] = r["devis_id"].map(cr["ht_initial"]).fillna(0.0)
    r["contrat_ht"] = r["devis_id"].map(cr["ht_revise"]).fillna(0.0)
    r["conso"] = np.where(r["budget"] > 0, r["depenses"] / r["budget"].replace(0, np.nan) * 100, 0.0)
    r["ecart"] = r["budget"] * r["avancement"] / 100 - r["depenses"]  # < 0 : on dépense plus que prévu à ce stade
    r["marge_prevue"] = r["contrat_ht"] - r["budget"]
    r["revenus_realises"] = r["contrat_ht"] * r["avancement"] / 100
    r["marge_reelle"] = r["revenus_realises"] - r["depenses"]
    av = r["avancement"]
    eac = np.where(av >= 100, r["depenses"], np.where(av >= 10, r["depenses"] / (av.replace(0, np.nan) / 100), np.maximum(r["budget"], r["depenses"])))
    r["cout_final_estime"] = np.nan_to_num(eac, nan=0.0)
    r["marge_estimee"] = r["contrat_ht"] - r["cout_final_estime"]
    r["marge_estimee_pct"] = np.where(r["contrat_ht"] > 0, r["marge_estimee"] / r["contrat_ht"].replace(0, np.nan) * 100, 0.0)
    f = data["factures"]
    f = f[f["statut"] != "Annulée"]
    ch_dev = data["chantiers"].set_index("id")["devis_id"]
    r["facture_ht"] = r["devis_id"].map(f.groupby("devis_id")["montant_ht"].sum()).fillna(0.0)
    return r[cols]


def prevoir(serie: pd.Series, horizon: int = 6) -> pd.DataFrame | None:
    """Prévision indicative : tendance linéaire sur les 12 derniers mois et bande d'incertitude à 80 %."""
    y = serie.astype(float).values[-12:]
    if len(y) < 6:
        return None
    x = np.arange(len(y))
    pente, origine = np.polyfit(x, y, 1)
    sigma = float(np.std(y - (origine + pente * x), ddof=2))
    xf = np.arange(len(y), len(y) + horizon)
    f = np.clip(origine + pente * xf, 0, None)
    return pd.DataFrame({"prevu": f, "bas": np.clip(f - 1.28 * sigma, 0, None), "haut": f + 1.28 * sigma})


def erreur_prevision(serie: pd.Series) -> float | None:
    """Test à l'aveugle : on prévoit les 3 derniers mois sans les connaître et on mesure l'écart moyen (%)."""
    y = serie.astype(float).values[-15:]
    if len(y) < 9:
        return None
    appris, reel = y[:-3], y[-3:]
    x = np.arange(len(appris))
    pente, origine = np.polyfit(x, appris, 1)
    prevu = np.clip(origine + pente * np.arange(len(appris), len(y)), 0, None)
    return float(np.abs(prevu - reel).sum() / max(np.abs(reel).sum(), 1) * 100)


def alertes(data: dict) -> list[dict]:
    """Centre d'alertes : tout ce qui demande une action."""
    auj = pd.Timestamp(date.today())
    res: list[dict] = []

    def ajout(niveau, titre, detail, page):
        res.append({"niveau": niveau, "titre": titre, "detail": detail, "page": page})

    ch = suivi_chantiers(data)
    bud_rev = budgets_chantiers(data).set_index("id")["budget_revise"]
    for _, c in ch.iterrows():
        if c["etat"] == "En retard":
            ajout("critique", c["nom"], f"{int(c['jours_retard'])} jours de retard", "chantiers")
        elif c["etat"] == "À risque":
            ajout("attention", c["nom"], f"Avancement {c['avancement']:.0f} % pour {c['theorique']:.0f} % attendu", "chantiers")
        if c["etat"] != "Terminé":
            b = float(bud_rev.get(c["id"], 0))
            if b and c["depenses"] > b:
                ajout("critique", c["nom"], f"Budget révisé dépassé : {fcfa(c['depenses'])} pour {fcfa(b)}", "finance")
            elif b and c["depenses"] / b * 100 > c["avancement"] + 15:
                ajout("attention", c["nom"], "Les dépenses avancent plus vite que les travaux", "finance")

    situ = situation_paiements(data)
    for _, s in situ[situ["echu_impaye"] > 0].iterrows():
        ajout("critique" if s["jours_retard"] > 30 else "attention", s["client"],
              f"Impayé de {fcfa(s['echu_impaye'])} depuis {int(s['jours_retard'])} jours", "finance")

    sf = situation_factures(data)
    retard_f = sf[sf["statut_paiement"] == "En retard"]
    if len(retard_f):
        ajout("critique" if int(retard_f["jours_retard"].max()) > 30 else "attention", f"{len(retard_f)} facture(s) échue(s) impayée(s)",
              f"{fcfa(retard_f['reste'].sum())} à encaisser", "factures")
    non_fact = echeances_a_facturer(data)
    non_fact = non_fact[non_fact["date_echeance"] < auj]
    if len(non_fact):
        ajout("attention", f"{len(non_fact)} échéance(s) échue(s) sans facture", f"{fcfa(non_fact['montant'].sum())} à facturer", "factures")
    sc_ = situation_commandes(data)
    if len(sc_[sc_["statut"] == "Soumise"]):
        ajout("info", f"{int((sc_['statut'] == 'Soumise').sum())} commande(s) à valider", fcfa(sc_[sc_["statut"] == "Soumise"]["montant"].sum()), "achats")
    if int(sc_["livraison_en_retard"].sum()):
        ajout("attention", f"{int(sc_['livraison_en_retard'].sum())} livraison(s) fournisseur en retard", ", ".join(sc_[sc_["livraison_en_retard"]]["fournisseur"].head(2)), "achats")
    sff_ = situation_factures_fournisseurs(data)
    ff_ret = sff_[sff_["statut_paiement"] == "En retard"]
    if len(ff_ret):
        ajout("attention", f"{len(ff_ret)} facture(s) fournisseur échue(s)", fcfa(ff_ret["reste"].sum()) + " à payer", "achats")
    di_ = data["demandes_info"]
    if len(di_[di_["statut"] == "Nouvelle"]):
        ajout("attention", f"{int((di_['statut'] == 'Nouvelle').sum())} demande(s) d'information client", "Reçue(s) via le portail client", "clients")
    dc_ = data["decisions_devis"]
    if len(dc_[dc_["statut"] == "À traiter"]):
        ajout("critique", f"{int((dc_['statut'] == 'À traiter').sum())} devis accepté(s) en ligne à confirmer", "Créez le contrat et l'échéancier", "devis")
    dd = depenses_detail(data)
    eng_ech = dd[(dd["statut"] == "Engagée") & dd["date_echeance"].notna() & (dd["date_echeance"] < auj)]
    if len(eng_ech):
        ajout("attention", f"{len(eng_ech)} engagement(s) de dépense échu(s) non payé(s)", fcfa(eng_ech["montant"].sum()), "finance")
    if not data["devis"].empty:
        pt = prevision_tresorerie(data)
        if pt["besoin"] > 0:
            ajout("critique", "Besoin de financement prévu", f"{fcfa(pt['besoin'])} dès {pt['premier_mois_negatif']:%m/%Y}", "finance")

    eo = echeances_ouvertes(data)
    proches = eo[(eo["date_echeance"] >= auj) & (eo["date_echeance"] <= auj + timedelta(days=7))]
    if len(proches):
        ajout("info", f"{len(proches)} échéance(s) à encaisser cette semaine", fcfa(proches["restant"].sum()), "paiements")

    attente = data["devis"][(data["devis"]["statut"] == "En attente") & (data["devis"]["date_devis"] <= auj - timedelta(days=int(PARAM["relance_jours"])))]
    if len(attente):
        ajout("attention", f"{len(attente)} devis sans réponse depuis plus de {int(PARAM["relance_jours"])} jours", fcfa(attente["prix_ttc"].sum()), "devis")

    inter = data["interactions"]
    if not inter.empty:
        noms = data["clients"].set_index("id")["nom"]
        dernier = inter.sort_values("date").groupby("client_id").tail(1)
        for _, i in dernier[dernier["prochaine_action"].notna() & (dernier["prochaine_action"] <= auj)].iterrows():
            ajout("attention", f"Relancer {noms.get(i['client_id'], '?')}", f"Prévu le {i['prochaine_action']:%d/%m/%Y}", "clients")

    jl = data["jalons"]
    jl_ret = jl[jl["date_reelle"].isna() & jl["date_prevue"].notna() & (jl["date_prevue"] < auj)]
    if len(jl_ret):
        ajout("attention", f"{len(jl_ret)} jalon(s) de projet en retard", ", ".join(jl_ret["libelle"].head(2)) + ("..." if len(jl_ret) > 2 else ""), "fiche_chantier")
    rk = data["risques"]
    rk_crit = rk[(rk["statut"] == "Ouvert") & (rk["probabilite"] * rk["impact"] >= 15)]
    if len(rk_crit):
        ajout("critique", f"{len(rk_crit)} risque(s) de projet critique(s)", ", ".join(rk_crit["description"].head(2)), "fiche_chantier")
    sit_a = data["situations"][data["situations"]["statut"] == "Soumise"]
    if len(sit_a):
        ajout("info", f"{len(sit_a)} situation(s) de travaux à valider", fcfa(sit_a["montant_travaux"].sum()), "fiche_chantier")
    av_p = data["avenants"][data["avenants"]["statut"] == "Proposé"]
    if len(av_p):
        ajout("info", f"{len(av_p)} avenant(s) en attente de décision", fcfa(av_p["montant"].sum()), "fiche_chantier")
    rc = data["receptions"]
    rc_ret = rc[(rc["statut"] == "Planifiée") & rc["date_prevue"].notna() & (rc["date_prevue"] < auj)]
    if len(rc_ret):
        ajout("attention", f"{len(rc_ret)} réception(s) de projet dépassée(s)", "Date prévue passée sans réalisation", "fiche_chantier")

    cl_ligne = data["clients"]
    recents = cl_ligne[(cl_ligne["source"] == SOURCE_EN_LIGNE) & cl_ligne["date_creation"].notna()
                       & (cl_ligne["date_creation"] >= auj - pd.Timedelta(days=14))]
    contactes = set(data["interactions"]["client_id"])
    for _, c in recents[~recents["id"].isin(contactes)].iterrows():
        ajout("attention", f"Nouveau client en ligne : {c['nom']}", f"À rappeler : {c['telephone'] or 'téléphone non renseigné'}", "clients")

    tk = data["taches"]
    tard = tk[(tk["statut"] != "Terminé") & tk["date_echeance"].notna() & (tk["date_echeance"] < auj)]
    if len(tard):
        ajout("attention", f"{len(tard)} tâche(s) en retard", ", ".join(tard["titre"].head(2)) + ("..." if len(tard) > 2 else ""), "taches")

    ordre = {"critique": 0, "attention": 1, "info": 2}
    return sorted(res, key=lambda a: ordre[a["niveau"]])


# =============================================================================
# 6. OUTILS D'AFFICHAGE
# =============================================================================
def fcfa(x: float) -> str:
    return f"{x:,.0f}".replace(",", " ") + f" {DEVISE}"


def court(x: float) -> str:
    for seuil, unite in ((1e9, "Md"), (1e6, "M"), (1e3, "k")):
        if abs(x) >= seuil:
            return f"{x / seuil:.1f}".replace(".", ",") + f" {unite}"
    return f"{x:.0f}"


def flash(message: str) -> None:
    st.session_state.flash = message
    st.session_state.nonce = st.session_state.get("nonce", 0) + 1  # vide les formulaires
    st.rerun()


def cle(nom: str) -> str:
    return f"{nom}_{st.session_state.get('nonce', 0)}"


# -----------------------------------------------------------------------------
# Listes de choix extensibles : « Autre » permet d'ajouter une nouvelle modalité, mémorisée pour la suite
# -----------------------------------------------------------------------------
LISTES_MODALITES = {  # nom : (liste de départ, colonnes où la valeur est enregistrée)
    "source": (SOURCES, [("clients", "source"), ("marketing", "source")]),
    "motif_refus": (MOTIFS_REFUS, [("devis", "motif_refus")]),
    "poste": (POSTES_EQUIPE, [("equipe", "poste")]),
    "categorie_doc": (CATEGORIES_DOC, [("documents", "categorie")]),
    "type_projet": (TYPES_PROJET, [("devis", "type_projet")]),
}


def cle_norm(texte: str) -> str:
    """Forme de comparaison : sans accents, majuscules, ponctuation ni espaces multiples."""
    t = unicodedata.normalize("NFKD", str(texte)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", " ", t).strip()


def modalites_ajoutees(data: dict, nom: str) -> list[str]:
    p = data["parametres"]
    ligne = p.loc[p["id"] == f"liste_{nom}", "valeur"]
    return [x for x in ligne.iloc[0].split("|") if x.strip()] if len(ligne) else []


def options_modalites(data: dict, nom: str) -> list[str]:
    """Liste de départ + modalités ajoutées + valeurs déjà présentes dans les données, sans doublon ni « Autre »."""
    base, colonnes = LISTES_MODALITES[nom]
    candidats = list(base) + modalites_ajoutees(data, nom)
    for table, col in colonnes:
        candidats += [str(x).strip() for x in data[table][col].dropna().unique()]
    res, vus = [], set()
    for o in candidats:
        k = cle_norm(o)
        if k and k != "autre" and k not in vus:
            vus.add(k)
            res.append(o.strip())
    return res


def champ_modalite(conteneur, libelle: str, nom: str, data: dict, courant: str = "", key: str = "", form: bool = False) -> dict:
    """Liste déroulante + « Autre » : un champ permet de saisir la nouvelle modalité."""
    options = options_modalites(data, nom)
    if courant and cle_norm(courant) not in {cle_norm(o) for o in options} | {"autre"}:
        options.append(courant)
    liste = options + ["Autre"]
    norm = [cle_norm(o) for o in liste]
    index = norm.index(cle_norm(courant)) if courant and cle_norm(courant) in norm else 0
    choix = conteneur.selectbox(libelle, liste, index=index, key=cle(f"{key}_m"))
    precision = ""
    if form or choix == "Autre":  # dans un formulaire, le champ ne peut pas apparaître à la demande : il reste visible
        precision = conteneur.text_input("Si « Autre » : nouvelle modalité", key=cle(f"{key}_p"),
                                         placeholder="Ex. : à remplir seulement si « Autre »" if form else "Saisissez la nouvelle modalité")
    return {"nom": nom, "choix": choix, "precision": precision, "options": options, "courant": courant}


def resoudre_modalite(ch: dict) -> tuple[str, str, bool]:
    """Renvoie (valeur retenue, message d'erreur, est une nouvelle modalité)."""
    if ch["choix"] != "Autre":
        return ch["choix"], "", False
    saisie = re.sub(r"\s+", " ", ch["precision"].replace("|", " ")).strip().lstrip("=").strip()
    if not saisie:
        if cle_norm(ch["courant"]) == "autre":
            return "Autre", "", False  # ancienne valeur conservée telle quelle
        return "", "Vous avez choisi « Autre » : saisissez la nouvelle modalité dans le champ prévu.", False
    k = cle_norm(saisie)
    if not k or k == "autre":
        return "", "Saisissez une vraie modalité (lettres ou chiffres), différente de « Autre ».", False
    if len(saisie) > 60:
        return "", "La modalité est trop longue (60 caractères maximum).", False
    for o in ch["options"]:
        if cle_norm(o) == k:
            return "", f"« {o} » existe déjà dans la liste : sélectionnez-la au lieu de la recréer.", False
    return saisie[0].upper() + saisie[1:], "", True


def memoriser_modalite(nom: str, valeur: str) -> None:
    """Ajoute définitivement la modalité à la liste (tout rôle peut compléter une liste de choix)."""
    ident = f"liste_{nom}"

    def op(d):
        existantes = modalites_ajoutees(d, nom)
        if cle_norm(valeur) in {cle_norm(x) for x in existantes}:
            return []
        valeurs = "|".join(existantes + [valeur])
        if ident in set(d["parametres"]["id"]):
            maj(d, "parametres", ident, {"valeur": valeurs})
        else:
            ajouter(d, "parametres", "PR", {"id": ident, "valeur": valeurs})
        return ["parametres"]
    modifier(op, action=f"Nouvelle modalité « {valeur} » ajoutée à la liste {nom}", ignorer_droits=True, permission="referentiel.modalite")


def valider_modalite(ch: dict) -> str | None:
    """Contrôle la saisie « Autre ». Affiche l'erreur et renvoie None si elle est refusée, sinon la valeur à enregistrer."""
    valeur, erreur, nouvelle = resoudre_modalite(ch)
    if erreur:
        st.error(erreur)
        return None
    if nouvelle:
        memoriser_modalite(ch["nom"], valeur)
    return valeur


def tableau(df: pd.DataFrame, montants=(), pourcents=(), dates=(), **noms) -> None:
    if df.empty:
        st.info("Aucune donnée pour le moment.")
        return
    vue = df[list(noms)].copy()
    config = {}
    for col, titre in noms.items():
        if col in montants:
            vue[col] = vue[col].map(fcfa)
            config[col] = st.column_config.TextColumn(titre)
        elif col in pourcents:
            config[col] = st.column_config.ProgressColumn(titre, min_value=0, max_value=100, format="%.0f %%")
        elif col in dates:
            config[col] = st.column_config.DateColumn(titre, format="DD/MM/YYYY")
        else:
            config[col] = st.column_config.Column(titre)
    st.dataframe(vue, hide_index=True, column_config=config, **PLEINE_LARGEUR)


def graphique(fig: go.Figure, titre: str, hauteur: int = 340, **layout) -> None:
    fig.update_layout(template="plotly_dark", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
                      title=dict(text=titre, font=dict(size=14), x=0.01, y=0.97, yanchor="top"), height=hauteur,
                      margin=dict(l=10, r=10, t=84, b=10), separators=", ", hovermode="closest",
                      legend=dict(orientation="h", y=1.0, yanchor="bottom", x=0, xanchor="left", font=dict(size=10)),
                      showlegend=layout.pop("showlegend", True), font=dict(color=TEXTE))
    fig.update_xaxes(gridcolor=BORD, zerolinecolor=BORD)
    fig.update_yaxes(gridcolor=BORD, zerolinecolor=BORD)
    fig.update_layout(**layout)
    st.plotly_chart(fig, config={"displayModeBar": False}, **PLEINE_LARGEUR)


def barres_h(labels, valeurs, textes, titre: str, couleur=BLEU) -> None:
    fig = go.Figure(go.Bar(x=valeurs, y=labels, orientation="h", marker_color=couleur,
                           text=textes, textposition="auto", hovertemplate="%{y} : %{text}<extra></extra>"))
    fig.update_yaxes(autorange="reversed")
    fig.update_xaxes(visible=False)
    graphique(fig, titre)


def pdf_devis(devis: pd.Series, client: pd.Series, lignes: list | None = None) -> bytes:
    def t(x) -> str:  # les polices PDF standard ne couvrent que le latin-1
        x = str(x).replace("’", "'").replace("œ", "oe").replace("–", "-").replace("—", "-")
        return x.encode("latin-1", "replace").decode("latin-1")

    pdf = FPDF()
    pdf.add_page()

    def ligne(texte, taille=10, style="", h=6, align="L"):
        pdf.set_font("Helvetica", style, taille)
        pdf.multi_cell(0, h, t(texte), align=align, new_x="LMARGIN", new_y="NEXT")

    ligne(CABINET["nom"], 16, "B", 8)
    ligne(f"{CABINET['adresse']}  |  {CABINET['telephone']}  |  {CABINET['email']}")
    if CABINET["ifu"]:
        ligne(f"IFU : {CABINET['ifu']}")
    pdf.ln(8)
    ligne(f"DEVIS N° {devis['id']}", 14, "B", 8, "R")
    ligne(f"Date : {devis['date_devis']:%d/%m/%Y}", align="R")
    pdf.ln(4)
    ligne(f"Client : {client['nom']}", 11, "B")
    ligne(f"{client['ville']}  {client['telephone']}")
    pdf.ln(6)
    ligne(f"Objet : {devis['objet']} ({devis['type_projet']})", 11)
    pdf.ln(4)
    tva = devis["prix_ttc"] - devis["prix_ht"]
    assujetti = float(devis["tva_pct"]) > 0
    if lignes:
        pdf.set_font("Helvetica", "B", 10)
        pdf.cell(120, 8, "Prestation", border=1, fill=False)
        pdf.cell(70, 8, "Montant HT", border=1, align="R", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "", 10)
        for nom, mt in lignes:
            pdf.cell(120, 8, t(nom[:60]), border=1)
            pdf.cell(70, 8, t(fcfa(mt)), border=1, align="R", new_x="LMARGIN", new_y="NEXT")
        pdf.ln(3)
    lignes_total = [("Montant hors taxes", devis["prix_ht"], "")]
    lignes_total += [(f"TVA ({devis['tva_pct']:g} %)", tva, ""), ("TOTAL TTC", devis["prix_ttc"], "B")] if assujetti else                     [("TVA : client non assujetti", 0, ""), ("NET A PAYER", devis["prix_ttc"], "B")]
    for libelle, montant, style in lignes_total:
        pdf.set_font("Helvetica", style, 11)
        pdf.cell(120, 9, t(libelle), border=1)
        pdf.cell(70, 9, t(fcfa(montant)), border=1, align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(8)
    if str(devis.get("conditions_paiement", "") or ""):
        ligne("Conditions de paiement : " + str(devis["conditions_paiement"]))
    ligne("Devis valable 30 jours à compter de sa date d'émission.")
    pdf.ln(16)
    ligne("Signature du client                                                        Le Cabinet")
    return bytes(pdf.output())


def detail_fournisseurs(data: dict) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Fiche complète de chaque fournisseur, et une ligne par matériau fourni."""
    fr, mt, dep = data["fournisseurs"], data["materiaux"], depenses_caisse(data)
    mt = mt.assign(total=mt["quantite"] * mt["prix_unitaire"])
    paye = dep.groupby(dep["fournisseur"].str.lower())["montant"].sum()
    fiche = fr.assign(
        nb_materiaux=fr["id"].map(mt.groupby("fournisseur_id").size()).fillna(0).astype(int),
        total_materiaux=fr["id"].map(mt.groupby("fournisseur_id")["total"].sum()).fillna(0.0),
        regle=fr["nom"].str.lower().map(paye).fillna(0.0))
    fiche = fiche[["id", "nom", "specialite", "telephone", "email", "ville", "delai_jours", "statut",
                   "nb_materiaux", "total_materiaux", "regle", "solde", "notes"]]
    fiche.columns = ["N°", "Fournisseur", "Spécialité", "Téléphone", "E-mail", "Ville", "Délai de livraison (jours)", "Statut",
                     "Nb de matériaux", f"Total matériaux ({DEVISE})", f"Déjà réglé ({DEVISE})", f"Solde dû ({DEVISE})", "Notes et conditions"]
    noms = fr.set_index("id")["nom"]
    detail = mt.assign(fournisseur=mt["fournisseur_id"].map(noms))[["fournisseur_id", "fournisseur", "materiau", "unite", "quantite", "prix_unitaire", "total"]]
    detail.columns = ["N° fournisseur", "Fournisseur", "Matériau", "Unité", "Quantité", f"Prix unitaire ({DEVISE})", f"Total ligne ({DEVISE})"]
    return fiche.sort_values("Fournisseur").reset_index(drop=True), detail.sort_values(["Fournisseur", "Matériau"]).reset_index(drop=True)


def mettre_en_forme(ws, ligne_entete: int = 1, titre: str | None = None, sommes=(), figer: str | None = None) -> None:
    """Mise en forme professionnelle d'une feuille : titre, en-têtes bleus, lignes alternées, formats, filtres, totaux."""
    from datetime import date as _d, datetime as _dt
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    h = ligne_entete
    n_cols = ws.max_column
    n = max(ws.max_row - h, 0)
    fin = Side(style="thin", color="CBD5E1")
    if titre:
        ws["A1"] = titre
        ws["A1"].font = Font(bold=True, size=13, color="1E3A8A")
    for c in ws[h]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1E3A8A")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[h].height = 32
    largeurs = {i: len(str(ws.cell(row=h, column=i).value or "")) * .85 for i in range(1, n_cols + 1)}
    for r in range(h + 1, h + 1 + n):
        for i in range(1, n_cols + 1):
            cel = ws.cell(row=r, column=i)
            v = cel.value
            cel.border = Border(bottom=fin)
            if r % 2 == 0:
                cel.fill = PatternFill("solid", fgColor="F1F5F9")
            if isinstance(v, bool) or v is None:
                continue
            if isinstance(v, (int, float)):
                cel.number_format = "#,##0" if float(v).is_integer() else "#,##0.00"
                cel.alignment = Alignment(horizontal="right")
                largeurs[i] = max(largeurs[i], len(f"{v:,.2f}" if not float(v).is_integer() else f"{v:,.0f}"))
            elif isinstance(v, (_dt, _d)):
                cel.number_format = "DD/MM/YYYY"
                cel.alignment = Alignment(horizontal="center")
                largeurs[i] = max(largeurs[i], 11)
            else:
                largeurs[i] = max(largeurs[i], len(str(v)))
    if n and sommes:
        noms = {ws.cell(row=h, column=i).value: i for i in range(1, n_cols + 1)}
        tot = h + n + 1
        ws.cell(row=tot, column=1, value="TOTAL")
        for i in range(1, n_cols + 1):
            cel = ws.cell(row=tot, column=i)
            cel.font, cel.fill = Font(bold=True), PatternFill("solid", fgColor="DBEAFE")
        for nom in sommes:
            if nom in noms:
                col = ws.cell(row=h, column=noms[nom]).column_letter
                cel = ws.cell(row=tot, column=noms[nom], value=f"=SUM({col}{h + 1}:{col}{h + n})")
                cel.number_format, cel.alignment = "#,##0", Alignment(horizontal="right")
    for i, w_ in largeurs.items():
        ws.column_dimensions[ws.cell(row=h, column=i).column_letter].width = min(max(11, w_ + 3), 50)
    if n:
        ws.auto_filter.ref = f"A{h}:{ws.cell(row=h, column=n_cols).column_letter}{h + n}"
    ws.freeze_panes = figer or f"A{h + 1}"
    ws.sheet_view.showGridLines = False


def feuille_pro(w: pd.ExcelWriter, nom: str, df: pd.DataFrame, titre: str, sommes=(), figer: str | None = None) -> None:
    df.to_excel(w, sheet_name=nom, index=False, startrow=2)
    mettre_en_forme(w.sheets[nom], 3, titre, sommes, figer)


def feuilles_fournisseurs(w: pd.ExcelWriter, data: dict) -> None:
    """Ajoute à un classeur Excel les feuilles « Fiche fournisseurs » et « Matériaux par fournisseur », mises en forme."""
    fiche, detail = detail_fournisseurs(data)
    quand = f"{date.today():%d/%m/%Y}"
    feuille_pro(w, "Fiche fournisseurs", fiche, f"{CABINET['nom']} - Fiche fournisseurs au {quand}",
                (f"Total matériaux ({DEVISE})", f"Déjà réglé ({DEVISE})", f"Solde dû ({DEVISE})", "Nb de matériaux"), "C4")
    feuille_pro(w, "Matériaux par fournisseur", detail, f"{CABINET['nom']} - Matériaux par fournisseur au {quand}", (f"Total ligne ({DEVISE})",))


def fournisseurs_docx(data: dict) -> bytes:
    """Dossier Word des fournisseurs : synthèse, puis une fiche détaillée par fournisseur."""
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
    fiche, detail = detail_fournisseurs(data)
    doc = Document()
    for sec in doc.sections:
        sec.left_margin = sec.right_margin = Cm(2)
        sec.top_margin = sec.bottom_margin = Cm(1.8)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)
    bleu = RGBColor(0x1E, 0x3A, 0x8A)

    def fond(cellule, couleur):
        p = cellule._tc.get_or_add_tcPr()
        e = OxmlElement("w:shd")
        e.set(qn("w:val"), "clear"); e.set(qn("w:color"), "auto"); e.set(qn("w:fill"), couleur)
        p.append(e)

    def tableau_word(entetes, lignes, largeurs=None, droite=()):
        t = doc.add_table(rows=1, cols=len(entetes))
        t.style = "Table Grid"
        for i, h in enumerate(entetes):
            c = t.rows[0].cells[i]
            c.text = ""
            r = c.paragraphs[0].add_run(h)
            r.bold, r.font.size, r.font.color.rgb = True, Pt(9), RGBColor(255, 255, 255)
            fond(c, "1E3A8A")
        for k, ligne in enumerate(lignes):
            cells = t.add_row().cells
            for i, v in enumerate(ligne):
                cells[i].text = ""
                run = cells[i].paragraphs[0].add_run(str(v))
                run.font.size = Pt(9)
                if i in droite:
                    cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
                if k % 2:
                    fond(cells[i], "F1F5F9")
        if largeurs:
            for row in t.rows:
                for i, w_ in enumerate(largeurs):
                    row.cells[i].width = Cm(w_)
        return t

    def nombre(x):
        return f"{x:,.0f}".replace(",", " ")

    titre = doc.add_paragraph()
    r = titre.add_run(CABINET["nom"])
    r.bold, r.font.size, r.font.color.rgb = True, Pt(18), bleu
    doc.add_paragraph(f"{CABINET['adresse']}  |  {CABINET['telephone']}  |  {CABINET['email']}")
    h = doc.add_heading("Dossier fournisseurs", level=1)
    h.runs[0].font.color.rgb = bleu
    doc.add_paragraph(f"Situation au {date.today():%d/%m/%Y}")

    doc.add_heading("Synthèse", level=2)
    tableau_word(["Indicateur", "Valeur"], [
        ["Nombre de fournisseurs", len(fiche)],
        ["Fournisseurs actifs", int((fiche["Statut"] == "Actif").sum())],
        ["Références de matériaux", len(detail)],
        [f"Valeur du catalogue ({DEVISE})", nombre(fiche[f"Total matériaux ({DEVISE})"].sum())],
        [f"Dettes fournisseurs ({DEVISE})", nombre(fiche[f"Solde dû ({DEVISE})"].sum())]], [9, 6], droite=(1,))

    doc.add_heading("Liste des fournisseurs", level=2)
    tableau_word(["N°", "Fournisseur", "Spécialité", "Ville", "Statut", f"Solde dû ({DEVISE})"],
                 [[r_["N°"], r_["Fournisseur"], r_["Spécialité"], r_["Ville"], r_["Statut"], nombre(r_[f"Solde dû ({DEVISE})"])] for _, r_ in fiche.iterrows()],
                 [1.8, 4.2, 3.8, 2.8, 2.4, 3.0], droite=(5,))

    for _, f in fiche.iterrows():
        doc.add_page_break()
        h = doc.add_heading(f"{f['Fournisseur']} ({f['N°']})", level=2)
        h.runs[0].font.color.rgb = bleu
        tableau_word(["Attribut", "Détail"], [
            ["Spécialité", f["Spécialité"] or "-"], ["Téléphone", f["Téléphone"] or "-"], ["E-mail", f["E-mail"] or "-"],
            ["Ville", f["Ville"] or "-"], ["Délai de livraison", f"{int(f['Délai de livraison (jours)'])} jour(s)"],
            ["Statut", f["Statut"]], [f"Total des matériaux ({DEVISE})", nombre(f[f"Total matériaux ({DEVISE})"])],
            [f"Déjà réglé ({DEVISE})", nombre(f[f"Déjà réglé ({DEVISE})"])], [f"Solde dû ({DEVISE})", nombre(f[f"Solde dû ({DEVISE})"])],
            ["Notes et conditions", f["Notes et conditions"] or "-"]], [6, 10])
        doc.add_paragraph()
        doc.add_paragraph().add_run("Matériaux fournis").bold = True
        mats = detail[detail["N° fournisseur"] == f["N°"]]
        if mats.empty:
            doc.add_paragraph("Aucun matériau enregistré.")
        else:
            tableau_word(["Matériau", "Unité", "Quantité", f"Prix unitaire ({DEVISE})", f"Total ({DEVISE})"],
                         [[m["Matériau"], m["Unité"], f"{m['Quantité']:g}", nombre(m[f"Prix unitaire ({DEVISE})"]), nombre(m[f"Total ligne ({DEVISE})"])] for _, m in mats.iterrows()],
                         [5.5, 3, 2.2, 3.2, 3.2], droite=(2, 3, 4))
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.add_run(f"Total : {nombre(mats[f'Total ligne ({DEVISE})'].sum())} {DEVISE}").bold = True
    tampon = io.BytesIO()
    doc.save(tampon)
    return tampon.getvalue()


def export_fournisseurs_excel(data: dict) -> bytes:
    tampon = io.BytesIO()
    with pd.ExcelWriter(tampon, engine="openpyxl") as w:
        feuilles_fournisseurs(w, data)
    return tampon.getvalue()


def export_excel(data: dict) -> bytes:
    tampon = io.BytesIO()
    with pd.ExcelWriter(tampon, engine="openpyxl") as writer:
        for t in SCHEMA:
            if t in TABLES_SENSIBLES:  # empreintes de mots de passe, secrets MFA, codes et journal de connexion : jamais exportés
                continue
            serialiser(t, data[t]).to_excel(writer, sheet_name=t, index=False)
            mettre_en_forme(writer.sheets[t])  # en-têtes en ligne 1 : le fichier reste restaurable
        feuilles_fournisseurs(writer, data)
    return tampon.getvalue()


# =============================================================================
# 6 bis. THÈME SOMBRE, COMPOSANTS VISUELS ET EN-TÊTE
# =============================================================================
@st.cache_resource
def appliquer_theme_sombre() -> bool:
    """Active le thème sombre : tout de suite pour les nouvelles sessions, et dans .streamlit/config.toml."""
    try:
        for cle_, val in {"theme.base": "dark", "theme.primaryColor": BLEU, "theme.backgroundColor": FOND,
                          "theme.secondaryBackgroundColor": CARTE, "theme.textColor": TEXTE}.items():
            st._config.set_option(cle_, val)
    except Exception:
        pass
    config = DOSSIER / ".streamlit" / "config.toml"
    contenu = (f'# PILOT-CABINET-THEME\n[theme]\nbase = "dark"\nprimaryColor = "{BLEU}"\n'
               f'backgroundColor = "{FOND}"\nsecondaryBackgroundColor = "{CARTE}"\ntextColor = "{TEXTE}"\n\n'
               '[browser]\ngatherUsageStats = false\n')
    try:
        ancien = config.read_text(encoding="utf-8") if config.exists() else None
        if ancien is None or ("PILOT-CABINET-THEME" not in ancien and 'primaryColor = "#2a78d6"' in ancien):
            config.parent.mkdir(exist_ok=True)
            config.write_text(contenu, encoding="utf-8")
    except OSError:
        pass
    return True


def design_et_bandeau() -> None:
    """Thème sombre façon tableau de bord BTP, barre d'information fixe et bloc profil."""
    bandeau = ""
    if AFFICHER_BANDEAU:
        bandeau = ('<div class="fixed-ticker"><marquee behavior="scroll" direction="left" scrollamount="5">'
                   '&nbsp; PILOT-CABINET &bull; INGÉNIERIE BÂTIMENT &amp; GÉNIE CIVIL &nbsp;&bull;&nbsp; '
                   'DEVIS, MARGES, ÉCHÉANCIERS &amp; SUIVI DES PROJETS EN TEMPS RÉEL &nbsp;&bull;&nbsp; '
                   'RECOUVREMENT, TRÉSORERIE, PRÉVISIONS &amp; ROI MARKETING &nbsp;&bull;&nbsp; SYSTÈME OPÉRATIONNEL'
                   '</marquee></div>')
    st.markdown("<style>" + textwrap.dedent(f"""
    .stApp {{ background: {FOND}; color: {TEXTE}; }}
    header[data-testid="stHeader"] {{ display: none !important; }}
    .block-container {{ padding-top: {'3.4rem' if AFFICHER_BANDEAU else '1.6rem'} !important; padding-bottom: 2.5rem !important; max-width: 1560px; }}
    [data-testid="stSidebar"] {{ background: #0d1526; border-right: 1px solid {BORD}; }}
    [data-testid="stSidebar"] > div:first-child {{ display: flex; flex-direction: column; padding-top: {'2.2rem' if AFFICHER_BANDEAU else '0'}; }}
    [data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {{ display: flex; flex-direction: column; }}
    [data-testid="stSidebar"] [data-testid="stSidebarNav"] {{ order: 1; }}
    [data-testid="stSidebarNav"] a, [data-testid="stSidebarNavLink"] {{ border-radius: 9px; margin-bottom: 2px; }}
    [data-testid="stSidebarNav"] a[aria-current="page"], [data-testid="stSidebarNavLink"][aria-current="page"] {{
        background: #2563eb !important; }}
    [data-testid="stSidebarNav"] a[aria-current="page"] *, [data-testid="stSidebarNavLink"][aria-current="page"] * {{ color: #fff !important; }}
    .sidebar-top-profil {{ order: -1; text-align: center; padding: 8px 0 14px; border-bottom: 1px solid {BORD}; margin-bottom: 10px; }}
    .sidebar-profil-titre {{ font-size: 1.05rem; font-weight: 800; letter-spacing: .5px; margin-top: 6px; }}
    .sidebar-profil-legende {{ font-size: .8rem; color: {TEXTE2}; margin: 3px 0 10px; }}
    .status-badge {{ display: inline-block; background: rgba(34,197,94,.13); color: #22c55e; border: 1px solid rgba(34,197,94,.4);
        padding: 4px 12px; border-radius: 20px; font-size: .72rem; font-weight: 600; }}
    .fixed-ticker {{ position: fixed; top: 0; left: 0; width: 100%; background: #070d1a; border-bottom: 1px solid #1d4ed8;
        padding: 7px 0; z-index: 999990; overflow: hidden; white-space: nowrap; }}
    .fixed-ticker marquee {{ font-family: monospace; font-size: .8rem; color: #60a5fa; font-weight: 700; letter-spacing: 1.2px; }}
    /* cartes */
    [data-testid="stMetric"] {{ background: {CARTE}; border: 1px solid {BORD}; border-radius: 12px; padding: 14px 16px; }}
    [data-testid="stVerticalBlockBorderWrapper"] {{ border-color: {BORD} !important; border-radius: 12px; }}
    [data-testid="stExpander"] {{ border-color: {BORD} !important; border-radius: 12px; background: {CARTE}; }}
    [data-testid="stTabs"] button[role="tab"] {{ font-weight: 600; }}
    .entete {{ display: flex; flex-direction: column; justify-content: center; }}
    .entete h1 {{ font-size: 1.55rem; font-weight: 800; margin: 0; padding: 0; line-height: 1.2; }}
    .entete p {{ color: {TEXTE2}; font-size: .85rem; margin: 2px 0 0; }}
    .puce {{ display: inline-flex; align-items: center; gap: 8px; background: {CARTE}; border: 1px solid {BORD};
        border-radius: 10px; padding: 8px 14px; font-size: .85rem; white-space: nowrap; }}
    .avatar {{ width: 34px; height: 34px; border-radius: 50%; background: linear-gradient(135deg,#2563eb,#8b5cf6);
        display: inline-flex; align-items: center; justify-content: center; font-weight: 700; font-size: .8rem; color: #fff; }}
    .avatar-photo {{ border-radius: 50%; object-fit: cover; flex: none; border: 2px solid #3b82f6; }}
    .puce-nom {{ line-height: 1.15; font-weight: 600; }}
    .puce-role {{ font-size: .7rem; color: {TEXTE2}; font-weight: 400; }}
    /* cartes KPI */
    .kpi-haut {{ display: flex; align-items: center; gap: 14px; margin-bottom: 8px; }}
    .kpi {{ display: block; position: relative; background: {CARTE};
        border: 1px solid {BORD}; border-radius: 14px; padding: 16px 18px; min-height: 112px; margin-bottom: 14px; }}
    .kpi-ico {{ width: 48px; height: 48px; flex: none; border-radius: 12px; display: flex; align-items: center; justify-content: center; font-size: 1.35rem; }}
    .kpi-corps {{ flex: 1; min-width: 0; }}
    .kpi-titre {{ font-size: .66rem; letter-spacing: .06em; text-transform: uppercase; color: {TEXTE2}; font-weight: 600; white-space: nowrap; }}
    .kpi-valeur {{ font-size: 1.6rem; font-weight: 800; line-height: 1.15; margin-top: 2px; white-space: nowrap; }}
    .kpi-unite {{ font-size: .75rem; color: {TEXTE2}; font-weight: 600; margin-left: 5px; }}
    .kpi-delta {{ font-size: .75rem; min-height: 1.1em; }}
    .kpi-sous {{ color: {TEXTE2}; }}
    .kpi-spark {{ position: absolute; right: 12px; bottom: 12px; }}
    .kpi-delta {{ max-width: calc(100% - 100px); }}
    /* tableaux HTML */
    .tbl {{ width: 100%; border-collapse: collapse; font-size: .84rem; }}
    .tbl th {{ text-align: left; color: {TEXTE2}; font-weight: 600; font-size: .74rem; padding: 8px 10px; border-bottom: 1px solid {BORD}; }}
    .tbl th, .tbl td {{ white-space: nowrap; }}
    .tbl .cellule-projet span {{ white-space: normal; min-width: 150px; }}
    .tbl td {{ padding: 10px; border-bottom: 1px solid #16213a; vertical-align: middle; }}
    .tbl tr:last-child td {{ border-bottom: 0; }}
    .vignette {{ width: 54px; height: 40px; border-radius: 6px; object-fit: cover; background: #1e293b; display: flex;
        align-items: center; justify-content: center; font-size: 1.1rem; }}
    .cellule-projet {{ display: flex; align-items: center; gap: 10px; font-weight: 600; }}
    .pastille {{ display: inline-block; padding: 3px 10px; border-radius: 6px; font-size: .72rem; font-weight: 600; color: #fff; }}
    .point {{ display: inline-block; width: 8px; height: 8px; border-radius: 50%; margin-right: 6px; }}
    .barre {{ display: inline-block; width: 60px; height: 6px; border-radius: 3px; background: #1e293b; vertical-align: middle; margin-right: 8px; overflow: hidden; }}
    .barre > span {{ display: block; height: 100%; border-radius: 3px; }}
    .alerte {{ display: flex; gap: 10px; padding: 8px 0; border-bottom: 1px solid {BORD}; font-size: .83rem; }}
    .alerte:last-child {{ border-bottom: 0; }}
    .carte-titre {{ font-weight: 700; font-size: .95rem; margin-bottom: 2px; }}
    """) + "</style>" + bandeau, unsafe_allow_html=True)


def bloc_identite_sidebar() -> None:
    """Photo, nom du cabinet et badge en haut de la barre latérale."""
    avatar_html = ""
    try:
        # photo personnalisée dans le dossier de données, sinon celle livrée avec le programme (version installée .exe)
        fichier_avatar = DOSSIER / PHOTO_PROFIL
        if not fichier_avatar.is_file():
            fichier_avatar = Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / PHOTO_PROFIL
        with open(fichier_avatar, "rb") as img_file:
            encoded_img = base64.b64encode(img_file.read()).decode()
        avatar_html = ('<div style="display:flex;justify-content:center;margin:4px 0 8px;">'
                       f'<img src="data:image/jpeg;base64,{encoded_img}" style="width:96px;height:96px;border-radius:50%;'
                       'object-fit:cover;object-position:center 20%;border:3px solid #22c55e;'
                       'box-shadow:0 0 15px rgba(34,197,94,.4);"></div>')
    except Exception:
        pass
    st.sidebar.markdown(
        '<div class="sidebar-top-profil">' + avatar_html
        + '<div class="sidebar-profil-titre">🏗️ PILOT-CABINET</div>'
        + f'<div class="sidebar-profil-legende">{html.escape(CABINET["nom"])}</div>'
        + '<span class="status-badge">● BUREAU D\'ÉTUDES &amp; PROJETS ACTIF</span></div>', unsafe_allow_html=True)


def sparkline(valeurs, couleur: str, w: int = 120, h: int = 40) -> str:
    v = np.asarray(valeurs, dtype=float)
    if len(v) < 2 or not np.isfinite(v).all():
        return ""
    ecart = (v.max() - v.min()) or 1.0
    xs = np.linspace(2, w - 2, len(v))
    ys = h - 5 - (v - v.min()) / ecart * (h - 10)
    pts = " ".join(f"{x:.1f},{y:.1f}" for x, y in zip(xs, ys))
    return (f'<svg width="{w}" height="{h}" viewBox="0 0 {w} {h}"><polygon points="2,{h} {pts} {w - 2},{h}" '
            f'fill="{couleur}" opacity=".14"/><polyline points="{pts}" fill="none" stroke="{couleur}" stroke-width="2" '
            'stroke-linecap="round" stroke-linejoin="round"/></svg>')


def delta_html(pct: float | None, texte: str, bon_si_hausse: bool = True) -> str:
    if pct is None:
        return f'<span class="kpi-sous">{html.escape(texte)}</span>'
    couleur = "#22c55e" if (pct >= 0) == bon_si_hausse else "#ef4444"
    montant = f"{abs(pct):.0f} %" if abs(pct) < 500 else "> 500 %"
    return (f'<span style="color:{couleur};font-weight:700">{"▲" if pct >= 0 else "▼"} {montant}</span> '
            f'<span class="kpi-sous">{html.escape(texte)}</span>')


def carte_kpi(icone: str, couleur: str, titre: str, valeur: str, delta: str = "", serie=None, unite: str = "") -> None:
    st.markdown(
        f'<div class="kpi"><div class="kpi-haut"><div class="kpi-ico" style="background:{couleur}26;color:{couleur}">{icone}</div>'
        f'<div class="kpi-corps"><div class="kpi-titre">{html.escape(titre)}</div>'
        f'<div class="kpi-valeur">{html.escape(valeur)}<span class="kpi-unite">{html.escape(unite)}</span></div></div></div>'
        f'<div class="kpi-spark">{sparkline(serie, couleur, 84, 34) if serie is not None else ""}</div>'
        f'<div class="kpi-delta">{delta}</div></div>', unsafe_allow_html=True)


MOIS_COURTS = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."]


def date_fr(d, court_: bool = True) -> str:
    if pd.isna(d):
        return ""
    return f"{d.day} {(MOIS_COURTS if court_ else NOMS_MOIS)[d.month - 1].lower() if not court_ else MOIS_COURTS[d.month - 1]} {d.year}"


@st.cache_data(show_spinner=False)
def avatar_b64(chemin: str, horodatage: float) -> str:
    return base64.b64encode(Path(chemin).read_bytes()).decode()


def dossier_equipe() -> Path:
    return DOSSIER_EQUIPE / "DEMO" if est_demo() else DOSSIER_EQUIPE


def avatar_html(nom: str, fichier: str = "", taille: int = 34) -> str:
    """Photo du membre si elle existe, sinon ses initiales."""
    chemin = dossier_equipe() / Path(fichier).name if fichier else None
    if chemin is not None and chemin.is_file():
        return (f'<img class="avatar-photo" alt="{html.escape(nom)}" style="width:{taille}px;height:{taille}px" '
                f'src="data:image/jpeg;base64,{avatar_b64(str(chemin), chemin.stat().st_mtime)}">')
    ini = "".join(m[0] for m in (nom or "?").replace(".", " ").split()[:2]).upper()
    return f'<span class="avatar" style="width:{taille}px;height:{taille}px">{html.escape(ini)}</span>'


def traiter_photo_membre(contenu: bytes) -> bytes:
    """Recadre la photo en carré de 320 px et la convertit en JPEG léger. Lève ValueError si l'image est illisible."""
    from PIL import Image, ImageOps
    try:
        with Image.open(io.BytesIO(contenu)) as im:
            im = ImageOps.fit(ImageOps.exif_transpose(im).convert("RGB"), (320, 320))
            tampon = io.BytesIO()
            im.save(tampon, "JPEG", quality=85)
        return tampon.getvalue()
    except Exception as erreur:
        raise ValueError("Image illisible : choisissez un fichier JPG ou PNG valide.") from erreur


def ecrire_photo_membre(ident: str, jpeg: bytes) -> str:
    dossier = dossier_equipe()
    dossier.mkdir(parents=True, exist_ok=True)
    nom = f"{re.sub(r'[^A-Za-z0-9-]', '', ident)}_{datetime.now():%Y%m%d%H%M%S}.jpg"
    (dossier / nom).write_bytes(jpeg)
    return nom


def supprimer_photo_membre(fichier: str) -> None:
    if fichier:
        (dossier_equipe() / Path(fichier).name).unlink(missing_ok=True)


def entete_page(titre: str, sous_titre: str = "", data: dict | None = None) -> None:
    """En-tête commun : titre, date du jour, cloche d'alertes et utilisateur connecté."""
    data = data or charger()
    user = utilisateur_courant()
    liste = alertes(data)
    graves = sum(a["niveau"] == "critique" for a in liste)
    membre = data["equipe"][data["equipe"]["nom"].str.lower() == (user["nom"] or "").lower()]
    avatar = avatar_html(user["nom"], membre.iloc[0]["photo"] if not membre.empty else "")
    a, b, c, d = st.columns([5, 2.1, 1.1, 2.6], vertical_alignment="center")
    a.markdown(f'<div class="entete"><h1>{html.escape(titre)}</h1><p>{html.escape(sous_titre)}</p></div>', unsafe_allow_html=True)
    jour = pd.Timestamp(date.today())
    b.markdown(f'<div class="puce">📅 {jour.day} {NOMS_MOIS[jour.month - 1].lower()} {jour.year}</div>', unsafe_allow_html=True)
    with c.popover(f"🔔 {len(liste)}"):
        if not liste:
            st.success("Aucune alerte : tout est sous contrôle.")
        else:
            st.markdown(f"**{len(liste)} alerte(s)** dont **{graves} critique(s)**")
            icones = {"critique": "🔴", "attention": "🟠", "info": "🔵"}
            st.markdown("".join(
                f'<div class="alerte"><span>{icones[x["niveau"]]}</span><div><b>{html.escape(x["titre"])}</b><br>'
                f'<span class="kpi-sous">{html.escape(x["detail"])}</span></div></div>' for x in liste[:8]), unsafe_allow_html=True)
            if len(liste) > 8:
                st.caption(f"+ {len(liste) - 8} autre(s) : voir « Centre d'alertes » sur le tableau de bord.")
    d.markdown(f'<div class="puce">{avatar}<span class="puce-nom">'
               f'{html.escape(user["nom"] or "Invité")}<br><span class="puce-role">{html.escape(user["role"])}</span></span></div>',
               unsafe_allow_html=True)
    st.write("")


@st.cache_data(show_spinner=False)
def miniature_b64(chemin: str, horodatage: float) -> str:
    from PIL import Image
    with Image.open(chemin) as im:
        im = im.convert("RGB")
        im.thumbnail((108, 80))
        tampon = io.BytesIO()
        im.save(tampon, "JPEG", quality=72)
    return base64.b64encode(tampon.getvalue()).decode()


COULEURS_ETAT = {"Dans les délais": ("En cours", BLEU), "À risque": ("À risque", JAUNE), "En retard": ("En retard", ROUGE),
                 "À venir": ("En attente", "#f97316"), "Terminé": ("Terminé", AQUA)}


def pastille_type(type_: str) -> str:
    couleur = PALETTE[zlib.crc32(type_.encode()) % len(PALETTE)]
    return f'<span class="pastille" style="background:{couleur}">{html.escape(type_)}</span>'


def tableau_projets_recents(data: dict, ch: pd.DataFrame, n: int = 6) -> None:
    if ch.empty:
        st.info("Aucun projet pour le moment.")
        return
    dv = data["devis"].set_index("id")
    photos = data["photos"].sort_values("date")
    lignes = ""
    vue = ch.assign(actif=(ch["etat"] != "Terminé").astype(int)).sort_values(["actif", "date_debut"], ascending=False).head(n)
    for _, c in vue.iterrows():
        vignette = '<div class="vignette">🏗️</div>'
        p = photos[photos["chantier_id"] == c["id"]]
        if not p.empty:
            chemin = chemin_photo(p.iloc[-1]["fichier"])
            if chemin:
                try:
                    vignette = f'<img class="vignette" src="data:image/jpeg;base64,{miniature_b64(str(chemin), chemin.stat().st_mtime)}">'
                except Exception:
                    pass
        libelle, couleur = COULEURS_ETAT[c["etat"]]
        type_ = str(dv["type_projet"].get(c["devis_id"], "")) or "Projet"
        budget = float(dv["prix_ht"].get(c["devis_id"], 0))
        av = float(c["avancement"])
        lignes += (f'<tr><td><div class="cellule-projet">{vignette}<span>{html.escape(c["nom"])}</span></div></td>'
                   f'<td>📍 {html.escape(c["localisation"] or "-")}</td><td>{pastille_type(type_)}</td>'
                   f'<td>{html.escape(c["responsable"] or "-")}</td>'
                   f'<td><span class="point" style="background:{couleur}"></span>{libelle}</td>'
                   f'<td><span class="barre"><span style="width:{av:.0f}%;background:{couleur}"></span></span>{av:.0f} %</td>'
                   f'<td>{fcfa(budget)}</td><td>{date_fr(c["date_fin_prevue"])}</td></tr>')
    st.markdown('<div style="overflow-x:auto"><table class="tbl"><thead><tr><th>Projet</th><th>Localisation</th><th>Type</th><th>Chef de projet</th>'
                f'<th>Statut</th><th>Avancement</th><th>Budget (HT)</th><th>Date de fin</th></tr></thead><tbody>{lignes}</tbody></table></div>',
                unsafe_allow_html=True)


# =============================================================================
# 7. PAGE : TABLEAU DE BORD
# =============================================================================
NOMS_MOIS = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
             "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"]


def nom_mois(periode: pd.Period) -> str:
    return f"{NOMS_MOIS[periode.month - 1]} {periode.year}"


def page_tableau_de_bord() -> None:
    data = charger()
    dv, dep = data["devis"], depenses_caisse(data)
    entete_page("Dashboard", "Vue d'ensemble de vos projets de construction", data)
    if dv.empty:
        st.info("Commencez par ajouter un client, puis créez son premier devis.")
        return

    auj = pd.Timestamp(date.today())
    f1, f2 = st.columns([3, 2], vertical_alignment="bottom")
    with f1:
        choix = st.segmented_control("Période", ["Un mois", "12 derniers mois", "Année en cours", "Tout"],
                                     default="Un mois", key="tb_periode") or "Un mois"
    fin, mois_choisi = auj, None
    if choix == "Un mois":
        dates = pd.concat([dv["date_devis"], dv["date_decision"], data["paiements"]["date_paiement"]]).dropna()
        courant = auj.to_period("M")
        premier = (dates.min() if len(dates) else auj).to_period("M")
        liste_mois = list(pd.period_range(min(premier, courant), courant, freq="M"))[::-1]
        with f2:
            mois_choisi = st.selectbox("Mois à visualiser", liste_mois, format_func=nom_mois, key=f"tb_mois_{est_demo()}")
        debut, fin = mois_choisi.start_time, mois_choisi.end_time
    elif choix == "12 derniers mois":
        debut = auj - pd.DateOffset(months=12)
    elif choix == "Année en cours":
        debut = pd.Timestamp(auj.year, 1, 1)
    else:
        debut = pd.Timestamp("1900-01-01")

    def activite(du, au):
        return (dv[(dv["statut"] == "Validé") & dv["date_decision"].between(du, au)],
                dv[(dv["statut"] == "Refusé") & dv["date_decision"].between(du, au)],
                dv[dv["date_devis"].between(du, au)],
                data["paiements"][data["paiements"]["date_paiement"].between(du, au)])

    signes, refuses, emis, pai = activite(debut, fin)
    situ, ch = situation_paiements(data), suivi_chantiers(data)
    hist = data["avancements"]

    # séries mensuelles sur les 12 mois qui se terminent au mois choisi (ou au mois courant)
    mois = pd.period_range(end=mois_choisi or auj.to_period("M"), periods=12, freq="M")
    tous_signes = dv[dv["statut"] == "Validé"]
    ca_m = serie_mensuelle(tous_signes, "date_decision", mois, "prix_ht")
    ttc_m = serie_mensuelle(tous_signes, "date_decision", mois, "prix_ttc")
    enc_m = serie_mensuelle(data["paiements"], "date_paiement", mois, "montant")
    dep_m = serie_mensuelle(dep, "date", mois, "montant")
    marge_m = serie_mensuelle(tous_signes.assign(marge=tous_signes["prix_ht"] - tous_signes["cout_revient"]), "date_decision", mois, "marge")
    devis_m = serie_mensuelle(dv, "date_devis", mois)
    tranches_m = serie_mensuelle(dv[dv["statut"] != "En attente"], "date_decision", mois)
    conv_m = (serie_mensuelle(tous_signes, "date_decision", mois) / tranches_m.replace(0, np.nan) * 100).fillna(0)
    jours_m = [min(p.end_time.normalize(), auj) for p in mois]
    actifs_m = [len(chantiers_actifs_a(ch, j)) for j in jours_m]
    avanc_m = []
    for j in jours_m:
        ids = chantiers_actifs_a(ch, j)["id"]
        av = avancement_a(hist, ids, j) if len(ids) and not hist.empty else pd.Series(dtype=float)
        avanc_m.append(float(av.mean()) if len(av) else 0.0)
    vue_mois = mois_choisi is not None
    partiel = vue_mois and mois_choisi == auj.to_period("M")
    if not vue_mois:
        d = lambda s, **k: ""
    elif partiel:
        d = lambda s, **k: '<span class="kpi-sous">mois en cours (partiel)</span>'
    else:
        d = lambda s, **k: delta_html(variation(s.iloc[-1], s.iloc[-2]), "vs mois dernier", **k)

    ref = min(fin, auj)
    actifs = chantiers_actifs_a(ch, ref)
    avance = avancement_a(hist, actifs["id"], ref) if not hist.empty and len(actifs) else actifs["avancement"]
    taux_achevement = float(avance.mean()) if len(avance) else 0.0
    ca, marge, encaisse = signes["prix_ht"].sum(), signes["prix_ht"].sum() - signes["cout_revient"].sum(), pai["montant"].sum()
    tranches = len(signes) + len(refuses)
    retard = int((ch["etat"] == "En retard").sum())
    n_impayes = int((situ["echu_impaye"] > 0).sum())
    texte_periode = {"Un mois": "", "12 derniers mois": "12 derniers mois", "Année en cours": "depuis janvier", "Tout": "depuis le début"}[choix]

    k = st.columns(4)
    with k[0]:
        carte_kpi("💼", BLEU, "Projets actifs", str(len(actifs)),
                  (d(pd.Series(actifs_m)) if vue_mois else "") or f'<span class="kpi-sous">{retard} en retard à ce jour</span>', actifs_m)
    with k[1]:
        carte_kpi("📊", VIOLET, "CA signé (HT)", court(ca), d(ca_m) or f'<span class="kpi-sous">{texte_periode}</span>', ca_m.values, DEVISE)
    with k[2]:
        carte_kpi("✅", AQUA, "Taux d'achèvement", f"{taux_achevement:.0f} %",
                  d(pd.Series(avanc_m)) or '<span class="kpi-sous">moyenne des projets actifs</span>', avanc_m)
    with k[3]:
        carte_kpi("🧾", JAUNE, "Impayés échus", f"{n_impayes}",
                  f'<span style="color:#ef4444;font-weight:700">{court(situ["echu_impaye"].sum())} {DEVISE}</span> <span class="kpi-sous">à ce jour</span>')
    k = st.columns(4)
    with k[0]:
        carte_kpi("💰", AQUA, "Encaissé (TTC)", court(encaisse), d(enc_m) or f'<span class="kpi-sous">{texte_periode}</span>', enc_m.values, DEVISE)
    with k[1]:
        carte_kpi("⏳", "#f97316", "Reste à encaisser", court(situ["reste"].sum()), '<span class="kpi-sous">sur les contrats signés, à ce jour</span>', None, DEVISE)
    with k[2]:
        carte_kpi("🎯", CYAN, "Taux de conversion", f"{len(signes) / tranches * 100:.0f} %" if tranches else "-",
                  f'<span class="kpi-sous">{len(emis)} devis émis · {tranches} tranchés</span>', conv_m.values)
    with k[3]:
        carte_kpi("📈", VIOLET, "Marge prévue", court(marge),
                  d(marge_m) or (f'<span class="kpi-sous">{marge / ca * 100:.1f} % du CA</span>'.replace(".", ",") if ca else ""), marge_m.values, DEVISE)

    g1, g2, g3 = st.columns([1.25, 1, 1.15])
    etiquettes = [m.strftime("%m/%Y") for m in mois]
    opacites = [1.0 if not vue_mois or m == mois_choisi else 0.4 for m in mois]
    with g1.container(border=True):
        fig = go.Figure()
        for nom, y, couleur in (("Signé (TTC)", ttc_m, BLEU), ("Encaissé (TTC)", enc_m, AQUA), ("Dépenses", dep_m, JAUNE)):
            fig.add_bar(x=etiquettes, y=y.values, name=nom, marker=dict(color=couleur, opacity=opacites),
                        hovertemplate="%{x} : %{y:,.0f} " + DEVISE + "<extra>" + nom + "</extra>")
        fig.update_xaxes(type="category", tickangle=-45)
        fig.update_layout(barmode="group", bargap=.25)
        graphique(fig, f"Activité sur 12 mois ({DEVISE})", 330)
    with g2.container(border=True):
        par_type = signes.groupby("type_projet")["prix_ht"].sum().sort_values(ascending=False)
        par_type = par_type[par_type > 0]
        if par_type.empty:
            st.markdown('<div class="carte-titre">Répartition du CA par type de projet</div>', unsafe_allow_html=True)
            st.info("Aucun contrat signé sur la période.")
        else:
            fig = go.Figure(go.Pie(labels=[f"{t} · {court(v)}" for t, v in par_type.items()], values=par_type.values, hole=.68,
                                   marker=dict(colors=PALETTE, line=dict(color=CARTE, width=2)), textinfo="percent", sort=False,
                                   hovertemplate="%{label}<br>%{percent}<extra></extra>"))
            fig.add_annotation(text=f"<b>{court(par_type.sum())}</b><br><span style='font-size:11px;color:{TEXTE2}'>{DEVISE} · total</span>",
                               showarrow=False, font=dict(size=18))
            graphique(fig, "Répartition du CA par type de projet", 330, showlegend=True,
                      margin=dict(l=10, r=10, t=60, b=90), legend=dict(orientation="h", y=-0.02, yanchor="top", x=0.5, xanchor="center", font=dict(size=10)))
    with g3.container(border=True):
        suivis = actifs.assign(budget=actifs["devis_id"].map(dv.set_index("id")["prix_ht"])).sort_values("budget", ascending=False).head(4)
        fig = go.Figure()
        for (_, c), couleur in zip(suivis.iterrows(), [BLEU, VIOLET, AQUA, JAUNE]):
            h_ = hist[hist["chantier_id"] == c["id"]].sort_values("date")
            h_ = h_[h_["date"] <= ref]
            if len(h_):
                fig.add_scatter(x=h_["date"], y=h_["avancement"], mode="lines+markers", name=c["nom"][:20],
                                line=dict(color=couleur, width=2), marker=dict(size=6),
                                hovertemplate="%{x|%d/%m/%Y} : %{y:.0f} %<extra>" + c["nom"][:26] + "</extra>")
        fig.update_yaxes(range=[0, 100], ticksuffix=" %")
        graphique(fig, "Avancement des projets (dans le temps)", 330, margin=dict(l=10, r=10, t=110, b=10))

    with st.container(border=True):
        a, b = st.columns([5, 1.2], vertical_alignment="center")
        a.markdown('<div class="carte-titre">Projets récents</div>', unsafe_allow_html=True)
        if "chantiers" in PAGES:
            b.page_link(PAGES["chantiers"], label="Voir tous les projets")
        tableau_projets_recents(data, ch)

    pilotage_strategique(data, {"debut": debut, "fin": fin, "auj": auj, "ch": ch, "situ": situ, "signes": signes, "pai": pai, "emis": emis,
                                "refuses": refuses, "libelle": nom_mois(mois_choisi) if mois_choisi is not None else texte_periode})

    st.subheader("Centre d'alertes et priorités")
    t0, t1, t2, t3 = st.tabs(["Toutes les alertes", "Impayés", "Projets en retard ou à risque", "Devis à relancer"])
    with t0:
        liste = alertes(data)
        icones = {"critique": "🔴", "attention": "🟠", "info": "🔵"}
        if not liste:
            st.success("Aucune alerte.")
        if liste:
            tableau(pd.DataFrame([{"n": f"{icones[x['niveau']]} {x['niveau'].capitalize()}", "titre": x["titre"], "detail": x["detail"]} for x in liste]),
                    n="Niveau", titre="Élément", detail="Détail")
    with t1:
        tableau(situ[situ["echu_impaye"] > 0].sort_values("echu_impaye", ascending=False),
                montants=("echu_impaye", "reste"), client="Client", telephone="Téléphone",
                objet="Contrat", echu_impaye="Échu impayé", jours_retard="Jours de retard", reste="Reste total")
    with t2:
        tableau(ch[ch["etat"].isin(["En retard", "À risque"])].sort_values("jours_retard", ascending=False),
                pourcents=("avancement", "theorique"), dates=("date_fin_prevue",),
                nom="Projet", responsable="Responsable", avancement="Réel", theorique="Attendu",
                date_fin_prevue="Fin prévue", jours_retard="Jours de retard", etat="État")
    with t3:
        relance = dv[(dv["statut"] == "En attente") & (dv["date_devis"] <= auj - timedelta(days=int(PARAM["relance_jours"])))]
        tableau(relance.merge(data["clients"][["id", "nom", "telephone"]].rename(columns={"id": "client_id"}),
                              on="client_id", how="left").sort_values("prix_ttc", ascending=False),
                montants=("prix_ttc",), dates=("date_devis",), id="Devis", nom="Client",
                telephone="Téléphone", objet="Objet", date_devis="Émis le", prix_ttc="Montant TTC")

    if vue_mois:
        noms_clients = data["clients"].set_index("id")["nom"]
        st.subheader(f"Détail : {nom_mois(mois_choisi)}")
        o1, o2, o3 = st.tabs(["Devis émis", "Contrats signés", "Paiements reçus"])
        with o1:
            tableau(emis.assign(client=emis["client_id"].map(noms_clients)).sort_values("date_devis"),
                    montants=("prix_ttc",), dates=("date_devis",), id="Devis", date_devis="Date",
                    client="Client", objet="Objet", prix_ttc="Montant TTC", statut="Statut")
        with o2:
            tableau(signes.assign(client=signes["client_id"].map(noms_clients)).sort_values("date_decision"),
                    montants=("prix_ttc",), dates=("date_decision",), id="Devis", date_decision="Signé le",
                    client="Client", objet="Objet", prix_ttc="Montant TTC")
        with o3:
            client_du_devis = dv.set_index("id")["client_id"].map(noms_clients)
            tableau(pai.assign(client=pai["devis_id"].map(client_du_devis)).sort_values("date_paiement"),
                    montants=("montant",), dates=("date_paiement",), devis_id="Devis", date_paiement="Date",
                    client="Client", montant="Montant", mode="Mode")


# =============================================================================
# 8. PAGE : CLIENTS
# =============================================================================
def champs_client(prefixe: str, defaut: dict) -> tuple[dict, dict]:
    """Champs d'une fiche client (à utiliser dans un formulaire). Renvoie (valeurs, choix de la source)."""
    a, b = st.columns(2)
    index = lambda options, v: options.index(v) if v in options else 0
    valeurs = {
        "nom": a.text_input("Nom ou raison sociale *", defaut.get("nom", ""), key=cle(prefixe + "nom")),
        "type": b.selectbox("Type", TYPES_CLIENT, index(TYPES_CLIENT, defaut.get("type")), key=cle(prefixe + "type")),
        "telephone": a.text_input("Téléphone *", defaut.get("telephone", ""), key=cle(prefixe + "tel"), max_chars=20, placeholder="70 12 34 56"),
        "email": b.text_input("E-mail", defaut.get("email", ""), key=cle(prefixe + "mail"), max_chars=120, placeholder="nom@domaine.com"),
        "ville": a.text_input("Ville / quartier", defaut.get("ville", ""), key=cle(prefixe + "ville")),
    }
    ch_source = champ_modalite(b, "Comment nous a-t-il connus ?", "source", charger(), defaut.get("source", ""), key=prefixe + "src", form=True)
    valeurs["source"] = ch_source["choix"]
    valeurs["notes"] = st.text_area("Notes", defaut.get("notes", ""), key=cle(prefixe + "notes"))
    return valeurs, ch_source


def page_clients() -> None:
    data = charger()
    cl = data["clients"]
    entete_page("Clients", "Fiches clients, historique et relances")
    liste, nouveau, fiche, relances, portail_t = st.tabs(["Liste et recherche", "Nouveau client", "Fiche et historique", "Relances", "Demandes du portail"])

    with liste:
        q = st.text_input("Rechercher (nom, téléphone, ville)", key="recherche_client")
        vue = cl
        if q:
            texte = cl["nom"] + " " + cl["telephone"] + " " + cl["ville"]
            vue = cl[texte.str.contains(q, case=False, regex=False)]
        st.caption(f"{len(vue)} client(s)")
        tableau(vue, id="N°", nom="Nom", type="Type", telephone="Téléphone", ville="Ville", source="Source")

    with nouveau:
        with st.form(cle("form_client")):
            valeurs, ch_source = champs_client("new", {})
            if st.form_submit_button("Enregistrer le client", type="primary"):
                valeurs, erreur = controler_client(valeurs, data)
                if erreur:
                    st.error(erreur)
                elif (src := valider_modalite(ch_source)) is None:
                    pass  # message d'erreur déjà affiché
                else:
                    valeurs["source"] = src
                    modifier(lambda d: ajouter(d, "clients", "CL", {"date_creation": date.today(), **valeurs}) and ["clients"])
                    flash("Client enregistré.")

    with relances:
        onglet_relances(data)

    with portail_t:
        onglet_demandes_portail(data)

    with fiche:
        if cl.empty:
            st.info("Aucun client.")
            return
        noms = cl.set_index("id")["nom"]
        ident = st.selectbox("Client", list(noms.index), format_func=lambda i: f"{noms[i]} ({i})", key="fiche_client")
        ligne = cl[cl["id"] == ident].iloc[0].to_dict()
        if ligne.get("message"):
            st.info("💬 Message du client (formulaire en ligne) : " + ligne["message"])
        hist = data["devis"][data["devis"]["client_id"] == ident]
        situ = situation_paiements(data)
        situ = situ[situ["devis_id"].isin(hist["id"])]
        a, b, c = st.columns(3)
        a.metric("Devis", len(hist), border=True)
        b.metric("Contrats signés TTC", court(situ["montant_ttc"].sum()), border=True)
        c.metric("Reste dû", court(situ["reste"].sum()), border=True)
        tableau(hist.sort_values("date_devis", ascending=False), montants=("prix_ttc",), dates=("date_devis",),
                id="Devis", date_devis="Date", objet="Objet", prix_ttc="Montant TTC", statut="Statut")
        section_interactions(data, ident, ligne)
        with st.expander("Modifier ou supprimer"):
            with st.form(cle(f"edit_{ident}")):
                valeurs, ch_source = champs_client(ident, ligne)
                if st.form_submit_button("Enregistrer les modifications"):
                    valeurs, erreur = controler_client(valeurs, data, ident_exclu=ident)
                    if erreur:
                        st.error(erreur)
                    elif (src := valider_modalite(ch_source)) is None:
                        pass
                    else:
                        valeurs["source"] = src
                        modifier(lambda d: (maj(d, "clients", ident, valeurs), ["clients"])[1])
                        flash("Fiche mise à jour.")
            if hist.empty and st.button("Supprimer ce client", key=cle("sup_cl")):
                modifier(lambda d: (supprimer(d, "clients", ident), ["clients"])[1])
                flash("Client supprimé.")


# =============================================================================
# 9 bis. PROJETS D'ÉTUDES (HONORAIRES), CONDITIONS DE PAIEMENT PAR PROJET, INTERVENANTS EXTERNES
# =============================================================================
NATURES = ["Travaux", "Études"]
PRESTATIONS_HONORAIRES = ["Étude architecturale", "Étude d'ingénierie", "Sécurité incendie", "Efficacité énergétique", "Étude de sol",
                          "Frais de permis de construction"]
PRESTATION_PERMIS = "Frais de permis de construction"   # débours : refacturé au réel, sans marge (sauf choix contraire)
PRESTATION_AUTRES = "Autres frais"
PHASES_ETUDE = ["Recueil des besoins", "Études préliminaires", "Avant-projet", "Études détaillées", "Dossier de permis", "Remise du dossier final"]
LIBELLES_ECHEANCES = ["Acompte", "Situation intermédiaire", "Solde à la réception"]
ROLE_EXTERNE = "Intervenant externe"


def calculer_honoraires(lignes: list[tuple[str, float]], frais_generaux_pct: float, marge_pct: float, tva_pct: float,
                        permis_avec_marge: bool = False) -> tuple[int, int, int, int, int]:
    """Honoraires d'un devis d'études.

    `lignes` : (prestation, montant). Les honoraires reçoivent frais généraux puis marge ; les frais de permis sont des débours
    refacturés au réel (sans frais généraux ni marge) sauf si `permis_avec_marge`. La TVA s'applique au total hors taxes (0 = non assujetti).
    Renvoie (honoraires, débours, coût de revient, prix HT, prix TTC)."""
    permis = sum(float(m) for p, m in lignes if p == PRESTATION_PERMIS)
    honoraires = sum(float(m) for p, m in lignes if p != PRESTATION_PERMIS)
    soumis = honoraires + (permis if permis_avec_marge else 0.0)
    hors = 0.0 if permis_avec_marge else permis
    cout = soumis * (1 + frais_generaux_pct / 100) + hors
    ht = soumis * (1 + frais_generaux_pct / 100) * (1 + marge_pct / 100) + hors
    return round(honoraires), round(permis), round(cout), round(ht), round(ht * (1 + tva_pct / 100))


def nature_du_devis(devis) -> str:
    return "Études" if str(devis.get("nature", "")) == "Études" else "Travaux"


def conditions_texte(acompte: float, inter: float) -> str:
    return f"Acompte {acompte:g} % · Intermédiaire {inter:g} % · Solde {100 - acompte - inter:g} %"


def echeances_facturees(d: dict, devis_id: str) -> set[str]:
    f = d["factures"]
    return set(f[(f["devis_id"] == devis_id) & (f["statut"] != "Annulée")]["echeance_id"]) - {""}


def appliquer_conditions_paiement(d: dict, devis_id: str, acompte: float, inter: float, accord_le, note: str = "") -> str:
    """Fixe les pourcentages de paiement négociés avec le client pour UN projet. Renvoie un message d'erreur, ou '' si c'est fait.

    Une échéance déjà facturée est verrouillée : son pourcentage ne peut plus changer. Les autres sont recalculées sur le montant TTC du
    contrat ; le solde absorbe les arrondis. Le total reste égal au montant TTC du devis."""
    dv = d["devis"].set_index("id")
    if devis_id not in dv.index or dv.at[devis_id, "statut"] != "Validé":
        return "Ce contrat n'est pas validé."
    solde = round(100 - acompte - inter, 2)
    if acompte < 0 or inter < 0 or solde < 0:
        return "Les pourcentages doivent être positifs et ne pas dépasser 100 % au total."
    total = float(dv.at[devis_id, "prix_ttc"])
    ech = d["echeances"][d["echeances"]["devis_id"] == devis_id]
    inconnues = set(ech["libelle"]) - set(LIBELLES_ECHEANCES)
    if inconnues:
        return "Cet échéancier a été personnalisé (" + ", ".join(sorted(inconnues)) + ") : modifiez-le échéance par échéance."
    cible = dict(zip(LIBELLES_ECHEANCES, [acompte, inter, solde]))
    facturees = echeances_facturees(d, devis_id)
    existantes = {r["libelle"]: r for _, r in ech.iterrows()}
    montants: dict[str, float] = {}
    for lib in LIBELLES_ECHEANCES:
        ligne = existantes.get(lib)
        if ligne is not None and ligne["id"] in facturees:
            pct_actuel = float(ligne["montant"]) / total * 100 if total else 0.0
            if abs(pct_actuel - cible[lib]) > 0.05:
                return f"« {lib} » est déjà facturé ({pct_actuel:.1f} %) : son pourcentage est verrouillé."
            montants[lib] = float(ligne["montant"])
        else:
            montants[lib] = float(round(total * cible[lib] / 100))
    libres = [lib for lib in reversed(LIBELLES_ECHEANCES) if existantes.get(lib) is None or existantes[lib]["id"] not in facturees]
    reste = total - sum(montants.values())
    absorbant = next((lib for lib in libres if cible[lib] > 0), None)
    if absorbant is None and abs(reste) > 1:
        return "Les échéances déjà facturées ne laissent aucune marge de répartition : vérifiez les pourcentages."
    if absorbant is not None:
        montants[absorbant] += reste
    ch = d["chantiers"][d["chantiers"]["devis_id"] == devis_id]
    debut = ch.iloc[0]["date_debut"] if len(ch) and pd.notna(ch.iloc[0]["date_debut"]) else pd.Timestamp(date.today())
    fin = ch.iloc[0]["date_fin_prevue"] if len(ch) and pd.notna(ch.iloc[0]["date_fin_prevue"]) else debut
    dates = {"Acompte": debut, "Situation intermédiaire": debut + (fin - debut) / 2, "Solde à la réception": fin}
    for lib in LIBELLES_ECHEANCES:
        ligne = existantes.get(lib)
        if montants[lib] > 0:
            if ligne is not None:
                maj(d, "echeances", ligne["id"], {"montant": montants[lib]})
            else:
                ajouter(d, "echeances", "EC", {"devis_id": devis_id, "libelle": lib, "montant": montants[lib], "date_echeance": pd.Timestamp(dates[lib]).normalize()})
        elif ligne is not None:
            supprimer(d, "echeances", ligne["id"])
    maj(d, "devis", devis_id, {"conditions_paiement": conditions_texte(acompte, inter), "conditions_date": accord_le, "conditions_notes": str(note)[:300]})
    return ""


# ---------------------------------------------------------------- intervenants externes : périmètre strictement limité
def membre_courant(data: dict) -> str:
    """Identifiant du membre d'équipe lié au compte connecté (intervenant externe)."""
    if est_demo():
        eq = data["equipe"]
        ext = eq[eq["type"] == "Externe"]
        return str(st.session_state.get("membre_demo") or (ext.iloc[0]["id"] if len(ext) else ""))
    return str(utilisateur_courant().get("membre_id") or "")


def est_externe() -> bool:
    return utilisateur_courant()["role"] == ROLE_EXTERNE


def projets_du_membre(data: dict, membre: str) -> set[str]:
    a = data["affectations"]
    return set(a[(a["membre_id"] == membre) & (a["membre_id"] != "")]["chantier_id"]) if membre else set()


TABLES_EXTERNES = {"chantiers", "taches", "documents", "phases", "jalons", "journal_chantier", "risques", "ordres_service", "receptions", "photos", "avancements"}


def perimetre_externe(data: dict) -> dict:
    """Données visibles d'un intervenant externe : UNIQUEMENT les projets qui lui sont affectés, jamais les finances, clients ou contrats.

    Toute autre table est renvoyée vide : même un oubli dans une page ne peut rien révéler."""
    if not est_externe():
        return data
    mes = projets_du_membre(data, membre_courant(data))
    vide = tables_vides()
    sortie = {t: vide[t] for t in SCHEMA}
    for t in TABLES_EXTERNES:
        df = data[t]
        sortie[t] = df[df["id"].isin(mes)].reset_index(drop=True) if t == "chantiers" else df[df["chantier_id"].isin(mes)].reset_index(drop=True)
    sortie["documents"] = sortie["documents"][sortie["documents"]["visible_externe"] == "oui"].reset_index(drop=True)
    ch = sortie["chantiers"].copy()
    ch["observations"] = ""  # notes internes du cabinet
    sortie["chantiers"] = ch
    sortie["taches"] = sortie["taches"][sortie["taches"]["responsable"].isin(
        set(data["equipe"].loc[data["equipe"]["id"] == membre_courant(data), "nom"]))].reset_index(drop=True)
    sortie["affectations"] = data["affectations"][data["affectations"]["membre_id"] == membre_courant(data)].reset_index(drop=True)
    return sortie


# ---------------------------------------------------------------- ESPACE INTERVENANT EXTERNE (lecture seule)
def entete_externe(titre: str, sous_titre: str, data: dict) -> None:
    entete_page(titre, sous_titre, data)
    aff = data["affectations"]
    if aff.empty:
        st.info("Aucun projet ne vous est encore affecté. Le cabinet vous donnera accès aux projets qui vous concernent.")
    else:
        st.caption("Accès limité aux projets qui vous sont affectés par le cabinet. Consultation uniquement.")


def page_fiche_projet_externe() -> None:
    """Fiche projet vue par un intervenant externe : technique uniquement, jamais de montants, de client ni de contrat."""
    data = perimetre_externe(charger())
    entete_externe("Fiche projet", "Projets qui vous sont affectés", data)
    ch = suivi_chantiers(data)
    if ch.empty:
        return
    noms = ch.set_index("id")["nom"]
    cid = st.selectbox("Projet", list(noms.index), format_func=lambda i: f"{i} | {noms[i]}", key="fiche_ext")
    c = ch[ch["id"] == cid].iloc[0]
    aff = data["affectations"]
    fonction = aff[aff["chantier_id"] == cid]["fonction"].iloc[0] if (aff["chantier_id"] == cid).any() else ""
    st.caption(f"{'Études' if c['nature'] == 'Études' else 'Chantier'} · {c['localisation'] or 'Lieu non renseigné'} · Début {c['date_debut']:%d/%m/%Y} · "
               f"Fin prévue {c['date_fin_prevue']:%d/%m/%Y}" + (f" · Votre fonction : {fonction}" if fonction else ""))
    g = lambda t: data[t][data[t]["chantier_id"] == cid]
    t1, t2, t3, t4, t5, t6, t7 = st.tabs(["Synthèse", "Phases", "Jalons", "Journal", "Ordres de service", "Risques", "Réception"])
    with t1:
        k = st.columns(3)
        libelle_etat, couleur_etat = COULEURS_ETAT[c["etat"]]
        with k[0]:
            carte_kpi("🏗️", couleur_etat, "Avancement", f"{c['avancement']:.0f} %", f'<span class="kpi-sous">attendu {c["theorique"]:.0f} % · {libelle_etat}</span>')
        jl = g("jalons")
        with k[1]:
            carte_kpi("🚩", BLEU, "Jalons atteints", f"{int((jl['statut'] == 'Atteint').sum())}/{len(jl)}")
        with k[2]:
            carte_kpi("⚠️", ROUGE, "Risques ouverts", str(int((g("risques")["statut"] == "Ouvert").sum())))
        gantt_phases(g("phases"))
    with t2:
        tableau(g("phases").sort_values("ordre"), dates=("date_debut", "date_fin_prevue", "date_fin_reelle"), pourcents=("avancement",),
                phase="Phase", date_debut="Début", date_fin_prevue="Fin prévue", date_fin_reelle="Fin réelle", avancement="Avancement", statut="Statut")
    with t3:
        tableau(jl.sort_values("date_prevue"), dates=("date_prevue", "date_reelle"), libelle="Jalon", date_prevue="Prévu le", date_reelle="Atteint le",
                statut="Statut", commentaire="Commentaire")
    with t4:
        tableau(g("journal_chantier").sort_values("date", ascending=False), dates=("date",), date="Date", meteo="Météo", travaux="Travaux", incidents="Incidents")
    with t5:
        tableau(g("ordres_service").sort_values("date", ascending=False), dates=("date",), numero="N°", date="Date", objet="Objet", emis_par="Émis par", statut="Statut")
    with t6:
        rk = g("risques")
        tableau(rk.assign(score=rk["probabilite"] * rk["impact"]).sort_values("score", ascending=False), description="Risque", categorie="Catégorie",
                score="Score", statut="Statut", mesure="Mesure")
    with t7:
        tableau(g("receptions").sort_values("date_prevue"), dates=("date_prevue", "date_reelle"), type="Type", date_prevue="Prévue le", date_reelle="Réalisée le",
                statut="Statut", reserves="Réserves")


def page_taches_externe() -> None:
    data = perimetre_externe(charger())
    entete_externe("Tâches", "Les tâches qui vous sont confiées", data)
    tk = data["taches"]
    noms_ch = data["chantiers"].set_index("id")["nom"]
    vue = tk.assign(projet=tk["chantier_id"].map(noms_ch).fillna("-")).sort_values("date_echeance")
    tableau(vue, dates=("date_echeance",), titre="Tâche", projet="Projet", priorite="Priorité", statut="Statut", date_echeance="Échéance", description="Description")


def page_documents_externe() -> None:
    data = perimetre_externe(charger())
    entete_externe("Documents", "Documents partagés par le cabinet pour vos projets", data)
    doc = data["documents"]
    noms_ch = data["chantiers"].set_index("id")["nom"]
    vue = doc.assign(lieu=doc["chantier_id"].map(noms_ch).fillna("-")).sort_values("date", ascending=False)
    tableau(vue, dates=("date",), id="N°", titre="Document", categorie="Catégorie", lieu="Projet", date="Date")
    if vue.empty:
        return
    m = vue.set_index("id")
    did = st.selectbox("Ouvrir un document", list(m.index), format_func=lambda i: f"{i} | {m.at[i, 'titre']}", key="doc_ext_sel")
    d = m.loc[did]
    chemin = dossier_documents() / Path(d["fichier"]).name if d["fichier"] else None
    if chemin and chemin.is_file():
        st.download_button("⬇️ Télécharger", chemin.read_bytes(), Path(d["fichier"]).name, key=f"dl_doc_ext_{did}")
    else:
        st.info("Fichier non disponible.")


# =============================================================================
# 9. PAGE : DEVIS & CONTRATS
# =============================================================================
def _ajouter_type_projet(cle_input: str, options_actuelles: list[str]) -> None:
    """Callback d'ajout d'un type de projet (exécuté avant l'instanciation des widgets)."""
    val_type = str(st.session_state.get(cle_input, "")).strip()
    if not val_type:
        st.session_state["dv_type_feedback"] = ("error", "Saisissez un nom de type de projet.")
        return
    existant = next((o for o in options_actuelles if cle_norm(o) == cle_norm(val_type)), None)
    if not cle_norm(val_type):
        st.session_state["dv_type_feedback"] = ("error", "Saisissez un nom de type de projet valide.")
        return
    if existant:
        st.session_state["dv_type_sel_pending"] = existant
        st.session_state["dv_type_feedback"] = ("info", f"« {existant} » existe déjà dans la liste : il a été sélectionné.")
        return
    else:
        val_type = val_type[0].upper() + val_type[1:]
        memoriser_modalite("type_projet", val_type)
        st.session_state.setdefault("types_projet_ajoutes", []).append(val_type)
        st.session_state["dv_type_sel_pending"] = val_type
        st.session_state["dv_type_feedback"] = ("success", f"Type « {val_type} » ajouté à la liste déroulante.")
    st.session_state["nonce"] = st.session_state.get("nonce", 0) + 1


def honoraires_devis(data: dict, devis_id: str) -> pd.DataFrame:
    h = data["honoraires"]
    return h[h["devis_id"] == devis_id].reset_index(drop=True)


def lignes_client_honoraires(lignes: pd.DataFrame, devis) -> list[tuple[str, float]]:
    """Lignes présentées au client : chaque prestation avec sa part de frais généraux et de marge (jamais le coût interne).
    Le total est exactement le prix HT du devis (l'arrondi est reporté sur la ligne la plus importante)."""
    if lignes.empty:
        return []
    k = (1 + float(devis["frais_generaux_pct"]) / 100) * (1 + float(devis["marge_pct"]) / 100)
    sorties = []
    for _, r in lignes.iterrows():
        nom = r["prestation"] + (f" : {r['libelle']}" if r["libelle"] else "")
        sorties.append([nom, float(round(float(r["montant"]) * (1.0 if r["debours"] == "oui" else k))), r["debours"] == "oui"])
    ecart = round(float(devis["prix_ht"])) - sum(x[1] for x in sorties)
    candidats = [x for x in sorties if not x[2]] or sorties
    max(candidats, key=lambda x: x[1])[1] += ecart
    return [(n, m) for n, m, _ in sorties]


def formulaire_devis_honoraires(data: dict, client_id: str) -> None:
    """Devis d'études : honoraires par prestation, frais généraux, marge, autres frais et TVA facultative."""
    st.caption("Cochez les prestations demandées : un client peut ne commander qu'une seule étude. Les frais de permis sont des débours "
               "refacturés au réel (sans marge, sauf si vous l'indiquez).")
    objet = st.text_input("Objet du devis *", key=cle("dh_objet"), placeholder="Ex. : Étude architecturale et étude de sol, villa R+1")
    st.markdown("**Honoraires par prestation**")
    lignes: list[tuple[str, str, float]] = []
    # prestations ajoutées par les utilisateurs : mémorisées avec les devis déjà enregistrés + celles créées pendant cette saisie
    deja = [x for x in data["honoraires"]["prestation"].unique() if x and x not in PRESTATIONS_HONORAIRES and x != PRESTATION_AUTRES]
    perso = st.session_state.setdefault("dh_perso", [])
    disponibles = list(dict.fromkeys(list(PRESTATIONS_HONORAIRES) + sorted(deja) + perso))
    for i, prest in enumerate(disponibles):
        a, b = st.columns([2.4, 1.3], vertical_alignment="center")
        inclure = a.checkbox(prest + (" (débours)" if prest == PRESTATION_PERMIS else ""), key=cle(f"dh_inc_{zlib.crc32(prest.encode())}"))
        montant = b.number_input(f"Montant ({DEVISE})", min_value=0, step=25000, key=cle(f"dh_mt_{zlib.crc32(prest.encode())}"), disabled=not inclure, label_visibility="collapsed")
        if inclure and montant > 0:
            lignes.append((prest, "", float(montant)))
    with st.expander("➕ Une prestation manque dans la liste ? Ajoutez-la"):
        n1, n2 = st.columns([3, 1], vertical_alignment="bottom")
        nouvelle_prest = n1.text_input("Nom de la nouvelle prestation", key=cle("dh_nouvelle"), max_chars=60, placeholder="Ex. : Topographie, Assistance au maître d'ouvrage")
        if n2.button("Ajouter à la liste", key=cle("dh_ajout")):
            nom_p = espaces(nouvelle_prest)
            if len(nom_p) < 3 or not re.fullmatch(r"[^\W\d_][\w '’().,/&\-]{2,59}", nom_p):
                st.error("Nom de prestation invalide (3 à 60 caractères, commencez par une lettre).")
            elif nom_p.lower() in {x.lower() for x in disponibles} | {PRESTATION_AUTRES.lower()}:
                st.error("Cette prestation existe déjà dans la liste.")
            elif not ecriture_autorisee(["honoraires"]):
                st.error("Votre rôle ne permet pas cette modification.")
            else:
                perso.append(nom_p)
                st.rerun()
        st.caption("Une prestation ajoutée reste proposée ensuite dans tous les nouveaux devis d'honoraires dès que le premier devis qui l'utilise est enregistré.")
    a, b = st.columns([2.4, 1.3], vertical_alignment="center")
    autre_lib = a.text_input("Autres frais (précisez, facultatif)", key=cle("dh_autre_lib"), placeholder="Ex. : Déplacements, reprographie", max_chars=80)
    autre_mt = b.number_input(f"Autres frais ({DEVISE})", min_value=0, step=10000, key=cle("dh_autre_mt"), label_visibility="collapsed")
    if autre_mt > 0 and espaces(autre_lib):
        lignes.append((PRESTATION_AUTRES, espaces(autre_lib)[:80], float(autre_mt)))
    a, b, c = st.columns(3)
    fg = a.number_input("Frais généraux (%)", 0.0, 100.0, float(PARAM["frais_generaux"]), key=cle("dh_fg"))
    marge = b.number_input("Marge sur coût de revient (%)", 0.0, 200.0, float(PARAM["marge"]), key=cle("dh_marge"))
    assujetti = c.toggle("Client soumis à la TVA", value=True, key=cle("dh_assujetti"), help="Désactivez pour un client non assujetti : le prix est alors net de TVA.")
    tva = st.number_input("Taux de TVA (%)", 0.0, 50.0, float(PARAM["tva"]), key=cle("dh_tva")) if assujetti else 0.0
    permis_avec_marge = False
    if any(x[0] == PRESTATION_PERMIS for x in lignes):
        permis_avec_marge = st.checkbox("Appliquer aussi les frais généraux et la marge aux frais de permis", key=cle("dh_permis_marge"))
    paires = [(x[0], x[2]) for x in lignes]
    honoraires, debours, cout, ht, ttc = calculer_honoraires(paires, fg, marge, tva, permis_avec_marge)
    k = st.columns(5)
    k[0].metric("Honoraires (coût)", court(honoraires), help=fcfa(honoraires), border=True)
    k[1].metric("Frais de permis", court(debours), help=fcfa(debours), border=True)
    k[2].metric("Marge", court(ht - cout), help=fcfa(ht - cout), border=True)
    k[3].metric("Prix HT", court(ht), help=fcfa(ht), border=True)
    k[4].metric("Prix TTC" if assujetti else "Net à payer", court(ttc), help=fcfa(ttc), border=True)
    st.caption(("Prix TTC" if assujetti else "Net à payer (client non assujetti à la TVA)") + f" : **{fcfa(ttc)}**")
    if st.button("Enregistrer le devis d'honoraires", type="primary", key=cle("dh_save")):
        if not espaces(objet):
            st.error("Renseignez l'objet du devis.")
        elif not lignes:
            st.error("Cochez au moins une prestation avec un montant.")
        else:
            ligne = {"client_id": client_id, "date_devis": date.today(), "objet": espaces(objet)[:160], "type_projet": "Études et honoraires",
                     "materiaux": 0, "main_oeuvre": 0, "equipement": 0, "sous_traitance": 0, "frais_generaux_pct": fg, "marge_pct": marge,
                     "tva_pct": tva, "cout_revient": cout, "prix_ht": ht, "prix_ttc": ttc, "statut": "En attente", "nature": "Études"}

            def creer(d):
                did = ajouter(d, "devis", "DV", ligne)
                for prest, lib, mt in lignes:
                    ajouter(d, "honoraires", "HN", {"devis_id": did, "prestation": prest, "libelle": lib, "montant": mt,
                                                    "debours": "oui" if prest == PRESTATION_PERMIS and not permis_avec_marge else "non"})
                return ["devis", "honoraires"]
            modifier(creer, action=f"Devis d'honoraires créé : {espaces(objet)[:60]}")
            flash("Devis d'honoraires enregistré avec le statut « En attente ».")


def page_devis() -> None:
    data = charger()
    cl, dv = data["clients"], data["devis"]
    entete_page("Devis et contrats", "Calcul automatique des prix, marges et PDF")
    liste, nouveau, recherche, gerer = st.tabs(["Tous les devis", "Nouveau devis", "Recherche", "Décision et PDF"])
    noms = cl.set_index("id")["nom"] if not cl.empty else pd.Series(dtype=str)
    types_dispos = liste_types_projet(dv)

    with liste:
        filtre = st.pills("Statut", STATUTS, selection_mode="multi", key="filtre_statut")
        vue = dv[dv["statut"].isin(filtre)] if filtre else dv
        vue = vue.assign(client=vue["client_id"].map(noms)).sort_values("date_devis", ascending=False)
        tableau(vue, montants=("cout_revient", "prix_ht", "prix_ttc"), dates=("date_devis",),
                id="N°", date_devis="Date", client="Client", objet="Objet", nature="Nature", cout_revient="Coût de revient",
                prix_ht="Prix HT", prix_ttc="Prix TTC", statut="Statut")

    with nouveau:
        if cl.empty:
            st.info("Ajoutez d'abord un client.")
        else:
            a, b = st.columns(2)
            client_id = a.selectbox("Client", list(noms.index), format_func=lambda i: f"{noms[i]} ({i})", key=cle("dv_client"))
            nature_sel = st.radio("Nature du devis", ["Travaux (chantier)", "Honoraires (études)"], horizontal=True, key=cle("dv_nature"),
                                  help="Deux devis distincts : les travaux (coûts directs) et les études (honoraires). Un même client peut avoir les deux.")
            if nature_sel.startswith("Honoraires"):
                formulaire_devis_honoraires(data, client_id)
            else:
                st.session_state.setdefault("types_projet_ajoutes", [])
                pending_type = st.session_state.pop("dv_type_sel_pending", None)
                if pending_type in types_dispos:
                    st.session_state["dv_type_sel"] = pending_type
                elif "dv_type_sel" in st.session_state and st.session_state["dv_type_sel"] not in types_dispos:
                    st.session_state["dv_type_sel"] = types_dispos[0]

                type_p = b.selectbox("Type de projet", types_dispos, key="dv_type_sel")
                with st.expander("Ajouter un nouveau type de projet"):
                    col_ajout, col_btn = st.columns([3, 1])
                    cle_input_type = cle("nouveau_type_projet")
                    col_ajout.text_input(
                        "Nouveau type de projet",
                        placeholder="Ex. : Hangar, Clôture, R+2...",
                        key=cle_input_type,
                    )
                    col_btn.button(
                        "Ajouter",
                        key=cle("btn_ajouter_type"),
                        on_click=_ajouter_type_projet,
                        args=(cle_input_type, types_dispos),
                    )
                    feedback = st.session_state.pop("dv_type_feedback", None)
                    if feedback:
                        niveau, message = feedback
                        getattr(st, niveau)(message)

                objet = st.text_input("Objet du devis *", key=cle("dv_objet"))
                st.markdown("**Coûts directs estimés**")
                cols = st.columns(4)
                couts = {champ: cols[i].number_input(f"{titre} ({DEVISE})", min_value=0, step=50000, key=cle("dv_" + champ))
                         for i, (champ, titre) in enumerate([("materiaux", "Matériaux"), ("main_oeuvre", "Main-d'oeuvre"),
                                                             ("equipement", "Équipement"), ("sous_traitance", "Sous-traitance")])}
                a, b, c = st.columns(3)
                fg = a.number_input("Frais généraux (%)", 0.0, 100.0, float(PARAM["frais_generaux"]), key=cle("dv_fg"))
                marge = b.number_input("Marge sur coût de revient (%)", 0.0, 200.0, float(PARAM["marge"]), key=cle("dv_marge"))
                tva = c.number_input("TVA (%)", 0.0, 50.0, float(PARAM["tva"]), key=cle("dv_tva"))
                cout, ht, ttc = calculer_prix(**couts, frais_generaux_pct=fg, marge_pct=marge, tva_pct=tva)
                a, b, c, d = st.columns(4)
                a.metric("Coût de revient", court(cout), help=fcfa(cout), border=True)
                b.metric("Marge", court(ht - cout), help=fcfa(ht - cout), border=True)
                c.metric("Prix HT", court(ht), help=fcfa(ht), border=True)
                d.metric("Prix final TTC", court(ttc), help=fcfa(ttc), border=True)
                st.caption(f"Prix final TTC : **{fcfa(ttc)}**")
                if st.button("Enregistrer le devis", type="primary", key=cle("dv_save")):
                    if not objet.strip() or cout <= 0:
                        st.error("Renseignez l'objet et au moins un coût.")
                    else:
                        ligne = {"client_id": client_id, "date_devis": date.today(), "objet": objet,
                                 "type_projet": type_p, **couts, "frais_generaux_pct": fg, "marge_pct": marge,
                                 "tva_pct": tva, "cout_revient": cout, "prix_ht": ht, "prix_ttc": ttc,
                                 "statut": "En attente"}
                        modifier(lambda d: ajouter(d, "devis", "DV", ligne) and ["devis"])
                        flash("Devis enregistré avec le statut « En attente ».")

    with recherche:
        if dv.empty:
            st.info("Aucun devis à rechercher.")
        else:
            r1, r2 = st.columns(2)
            rech_num = r1.text_input("Numéro de devis", placeholder="Ex. : DV-0001", key="rech_dv_num")
            rech_client = r2.text_input("Client", placeholder="Nom du client", key="rech_dv_client")

            mode_date = st.radio(
                "Filtre par date d'émission",
                ["Tous", "Date exacte", "Jour / Mois / Année"],
                horizontal=True,
                key="rech_dv_mode_date",
            )
            date_exacte = None
            rech_jour = rech_mois = rech_annee = "Tous"
            if mode_date == "Date exacte":
                date_exacte = st.date_input("Date exacte", value=date.today(), format="DD/MM/YYYY", key="rech_dv_date_exacte")
            elif mode_date == "Jour / Mois / Année":
                d1, d2, d3 = st.columns(3)
                jours_dispos = ["Tous"] + [f"{j:02d}" for j in range(1, 32)]
                mois_dispos = ["Tous"] + [f"{m:02d}" for m in range(1, 13)]
                annees_valides = sorted(dv["date_devis"].dropna().dt.year.unique().astype(int), reverse=True)
                annees_dispos = ["Tous"] + [str(a) for a in annees_valides]
                rech_jour = d1.selectbox("Jour", jours_dispos, key="rech_dv_jour")
                rech_mois = d2.selectbox("Mois", mois_dispos, key="rech_dv_mois")
                rech_annee = d3.selectbox("Année", annees_dispos, key="rech_dv_annee")

            res = dv.assign(client=dv["client_id"].map(noms).fillna("")).copy()
            if rech_num.strip():
                res = res[res["id"].str.contains(rech_num.strip(), case=False, regex=False)]
            if rech_client.strip():
                res = res[res["client"].str.contains(rech_client.strip(), case=False, regex=False)]
            if mode_date == "Date exacte" and date_exacte is not None:
                res = res[res["date_devis"].dt.date == date_exacte]
            elif mode_date == "Jour / Mois / Année":
                if rech_jour != "Tous":
                    res = res[res["date_devis"].dt.day == int(rech_jour)]
                if rech_mois != "Tous":
                    res = res[res["date_devis"].dt.month == int(rech_mois)]
                if rech_annee != "Tous":
                    res = res[res["date_devis"].dt.year == int(rech_annee)]

            res = res.sort_values("date_devis", ascending=False)
            st.caption(f"{len(res)} devis trouvé(s)")
            tableau(res, montants=("cout_revient", "prix_ht", "prix_ttc"), dates=("date_devis",),
                    id="N°", date_devis="Date", client="Client", objet="Objet", nature="Nature", type_projet="Type",
                    prix_ht="Prix HT", prix_ttc="Prix TTC", statut="Statut")

    with gerer:
        if dv.empty:
            st.info("Aucun devis.")
            return
        ordre = dv.sort_values("date_devis", ascending=False).set_index("id")
        ident = st.selectbox("Devis", list(ordre.index), key="gerer_devis",
                             format_func=lambda i: f"{i} | {noms.get(ordre.at[i, 'client_id'], '?')} | {ordre.at[i, 'objet']} | {ordre.at[i, 'statut']}")
        devis = dv[dv["id"] == ident].iloc[0]
        client = cl[cl["id"] == devis["client_id"]]
        st.write(f"Montant TTC : **{fcfa(devis['prix_ttc'])}** (statut : {devis['statut']})")
        if nature_du_devis(devis) == "Études":
            st.caption("Devis d'honoraires (études). Détail interne : montants avant frais généraux et marge.")
            tableau(honoraires_devis(data, ident)[["prestation", "libelle", "montant"]], montants=("montant",), prestation="Prestation", libelle="Précision", montant="Montant (coût)")
        if devis["conditions_paiement"]:
            st.caption(f"Conditions de paiement : {devis['conditions_paiement']}")
        if not client.empty:
            st.download_button("Télécharger le devis en PDF", pdf_devis(devis, client.iloc[0], lignes_client_honoraires(honoraires_devis(data, ident), devis)),
                               f"{ident}.pdf", "application/pdf")
        if devis["statut"] != "En attente":
            return
        dec = data["decisions_devis"]
        dec = dec[(dec["devis_id"] == ident) & (dec["statut"] == "À traiter")]
        if len(dec):
            x = dec.iloc[0]
            st.warning(f"Le client a accepté ce devis en ligne le {x['date']:%d/%m/%Y}" + (f" : « {x['commentaire']} »" if x["commentaire"] else "")
                       + ". Confirmez le contrat ci-dessous (responsable, début du projet, acomptes).")
        decision = st.radio("Décision du client", ["Validé", "Refusé"], horizontal=True, key=cle("decision"))
        if decision == "Refusé":
            ch_motif = champ_modalite(st, "Motif du refus", "motif_refus", data, key="motif")
            if st.button("Enregistrer le refus", key=cle("refus")) and (motif := valider_modalite(ch_motif)) is not None:
                def refuser(d):
                    maj(d, "devis", ident, {"statut": "Refusé", "date_decision": date.today(), "motif_refus": motif})
                    return ["devis"] + (["decisions_devis"] if clore_decisions(d, ident) else [])
                modifier(refuser)
                flash("Refus enregistré.")
        else:
            st.markdown("La validation crée le **contrat**, le **projet** et l'**échéancier**.")
            a, b, c = st.columns(3)
            debut = a.date_input("Début du projet", date.today(), key=cle("debut"), format="DD/MM/YYYY")
            duree = b.number_input("Durée prévue (jours)", 1, 2000, 120, key=cle("duree"))
            resp = choix_responsable(c, "Responsable *", data, "", key=cle("resp"), vide=True, internes_seulement=True)
            a, b, c = st.columns(3)
            etudes = nature_du_devis(devis) == "Études"
            def_a, def_i = (50.0, 0.0) if etudes else (float(PARAM["acompte"]), float(PARAM["intermediaire"]))
            peut_fixer = autorise("projet.conditions_paiement")
            acompte = a.number_input("Acompte (%)", 0.0, 100.0, def_a, step=5.0, format="%.1f", key=cle(f"acompte_{ident}"), disabled=not peut_fixer)
            inter = b.number_input("Intermédiaire (%)", 0.0, 100.0, def_i, step=5.0, format="%.1f", key=cle(f"inter_{ident}"), disabled=not peut_fixer)
            c.metric("Solde à la réception", f"{100 - acompte - inter:g} %")
            if not peut_fixer:
                st.caption("Les pourcentages négociés avec le client sont fixés par l'administrateur (valeurs par défaut appliquées ici).")
            if st.button("Valider le contrat", type="primary", key=cle("valider")):
                if acompte + inter > 100:
                    st.error("Acompte et intermédiaire dépassent 100 %.")
                elif not resp.strip():
                    st.error("Indiquez le responsable du projet.")
                else:
                    def valider(d):
                        actuel = d["devis"].set_index("id").at[ident, "statut"]
                        if actuel != "En attente":  # déjà traité par un autre utilisateur
                            return []
                        fin = debut + timedelta(days=int(duree))
                        a_eff, i_eff = (acompte, inter) if autorise("projet.conditions_paiement") else (def_a, def_i)  # contrôle côté serveur
                        maj(d, "devis", ident, {"statut": "Validé", "date_decision": date.today(),
                                                "conditions_paiement": conditions_texte(a_eff, i_eff), "conditions_date": date.today()})
                        ville = client.iloc[0]["ville"] if not client.empty else ""
                        ajouter(d, "chantiers", "CH", {"devis_id": ident, "nom": devis["objet"], "localisation": ville,
                                                       "responsable": resp, "date_debut": debut,
                                                       "date_fin_prevue": fin, "avancement": 0, "nature": "Études" if etudes else "Travaux"})
                        for libelle, montant, quand in echeancier_type(devis["prix_ttc"], debut, fin, a_eff, i_eff):
                            ajouter(d, "echeances", "EC", {"devis_id": ident, "libelle": libelle,
                                                           "montant": montant, "date_echeance": quand})
                        return ["devis", "chantiers", "echeances"] + (["decisions_devis"] if clore_decisions(d, ident) else [])
                    modifier(valider)
                    flash("Contrat validé : projet et échéancier créés.")


# =============================================================================
# 10. PAGE : CHANTIERS
# =============================================================================
def page_chantiers() -> None:
    data = charger()
    entete_page("Suivi des projets", "Planning, avancement et alertes")
    ch = suivi_chantiers(data)
    if ch.empty:
        st.info("Un projet est créé automatiquement quand un devis est validé.")
        return

    cols = st.columns(4)
    for col, etat in zip(cols, ["Dans les délais", "À risque", "En retard", "Terminé"]):
        col.metric(etat, int((ch["etat"] == etat).sum()), border=True)
    st.caption("« À risque » : l'avancement réel a plus de 20 points de retard sur le calendrier.")
    with st.expander("Planning des projets (diagramme de Gantt)", expanded=True):
        planning_gantt(ch)
    pb = [a for a in alertes(data) if a["page"] in ("chantiers", "finance") and a["niveau"] != "info"]
    if pb:
        with st.expander(f"Alertes projets ({len(pb)})"):
            for x in pb[:15]:
                st.markdown(f"{'🔴' if x['niveau'] == 'critique' else '🟠'} **{x['titre']}** : {x['detail']}")

    with st.expander("Recherche intelligente (N° projet, date début, date fin)", expanded=False):
        r1, r2, r3 = st.columns(3)
        rech_num_ch = r1.text_input("Numéro de projet", placeholder="Ex. : CH-0001", key="rech_ch_num")
        rech_texte_ch = r2.text_input("Nom / lieu / responsable", placeholder="Recherche libre", key="rech_ch_texte")
        type_fin = r3.selectbox("Colonne de date de fin", ["Fin prévue", "Fin réelle"], key="rech_ch_type_fin")

        d1, d2, d3, d4 = st.columns(4)
        debut_min = d1.date_input("Début à partir du", value=None, format="DD/MM/YYYY", key="rech_ch_deb_min")
        debut_max = d2.date_input("Début jusqu'au", value=None, format="DD/MM/YYYY", key="rech_ch_deb_max")
        fin_min = d3.date_input(f"{type_fin} à partir du", value=None, format="DD/MM/YYYY", key="rech_ch_fin_min")
        fin_max = d4.date_input(f"{type_fin} jusqu'au", value=None, format="DD/MM/YYYY", key="rech_ch_fin_max")

    etats = st.pills("Filtrer", ["Dans les délais", "À risque", "En retard", "À venir", "Terminé"],
                     selection_mode="multi", default=["Dans les délais", "À risque", "En retard", "À venir"],
                     key="filtre_etat")
    vue = ch[ch["etat"].isin(etats)] if etats else ch

    if rech_num_ch.strip():
        vue = vue[vue["id"].str.contains(rech_num_ch.strip(), case=False, regex=False)]
    if rech_texte_ch.strip():
        mot = rech_texte_ch.strip()
        masque_texte = (
            vue["nom"].str.contains(mot, case=False, regex=False)
            | vue["localisation"].str.contains(mot, case=False, regex=False)
            | vue["responsable"].str.contains(mot, case=False, regex=False)
            | vue["id"].str.contains(mot, case=False, regex=False)
        )
        vue = vue[masque_texte]
    if debut_min is not None:
        vue = vue[vue["date_debut"].notna() & (vue["date_debut"].dt.date >= debut_min)]
    if debut_max is not None:
        vue = vue[vue["date_debut"].notna() & (vue["date_debut"].dt.date <= debut_max)]

    col_fin = "date_fin_prevue" if type_fin == "Fin prévue" else "date_fin_reelle"
    if fin_min is not None:
        vue = vue[vue[col_fin].notna() & (vue[col_fin].dt.date >= fin_min)]
    if fin_max is not None:
        vue = vue[vue[col_fin].notna() & (vue[col_fin].dt.date <= fin_max)]

    st.caption(f"{len(vue)} projet(s) affiché(s)")
    tableau(vue.sort_values("date_fin_prevue"), pourcents=("avancement", "theorique"),
            dates=("date_debut", "date_fin_prevue"), id="N°", nom="Projet", responsable="Responsable",
            date_debut="Début", date_fin_prevue="Fin prévue", avancement="Réel", theorique="Attendu", etat="État")

    st.subheader("Mettre à jour un projet")
    noms = ch.set_index("id")["nom"]
    ident = st.selectbox("Projet", list(noms.index), format_func=lambda i: f"{i} | {noms[i]}", key="maj_chantier")
    c = ch[ch["id"] == ident].iloc[0]
    budget = data["devis"].set_index("id")["cout_revient"].get(c["devis_id"], 0)

    with st.form(cle(f"ch_{ident}")):
        a, b = st.columns(2)
        avancement = a.slider("Avancement (%)", 0, 100, int(c["avancement"]))
        responsable = choix_responsable(b, "Responsable", data, c["responsable"], key=cle(f"ch_resp_{ident}"))
        if c["responsable"] and c["responsable"] not in noms_equipe(data):
            b.caption("Le responsable actuel ne figure pas dans l'équipe : choisissez un membre.")
        fin = a.date_input("Fin prévue", c["date_fin_prevue"].date(), format="DD/MM/YYYY")
        b.text_input("Dépenses constatées (calculées)", fcfa(c["depenses"]), disabled=True, help="Somme des dépenses payées et engagées du projet : à saisir dans États financiers > Dépenses.")
        obs = st.text_area("Observations", c["observations"])
        if st.form_submit_button("Enregistrer", type="primary"):
            reelle = None
            if avancement == 100:
                reelle = c["date_fin_reelle"] if pd.notna(c["date_fin_reelle"]) else date.today()

            def enregistrer(d):
                maj(d, "chantiers", ident, {"avancement": avancement, "responsable": responsable,
                                            "date_fin_prevue": fin,
                                            "observations": obs, "date_fin_reelle": reelle})
                if avancement != int(c["avancement"]):
                    ajouter(d, "avancements", "AV", {"chantier_id": ident, "date": date.today(), "avancement": avancement})
                    return ["chantiers", "avancements"]
                return ["chantiers"]
            modifier(enregistrer, action=f"Projet {ident} mis à jour ({avancement} %)")
            flash("Projet mis à jour.")

    if budget:
        conso = c["depenses"] / budget * 100
        st.write(f"Budget consommé : **{conso:.0f} %** ({fcfa(c['depenses'])} sur {fcfa(budget)})")
        st.progress(min(conso / 100, 1.0))
        if conso > c["avancement"] + 15:
            st.warning("Les dépenses avancent plus vite que les travaux : risque de dépassement.")

    section_photos(data, ident)


# -----------------------------------------------------------------------------
# Photos de chantier : prendre, vérifier, reprendre ou enregistrer
# -----------------------------------------------------------------------------
def dossier_photos() -> Path:
    """Les essais en démonstration sont rangés à part, pour ne pas se mélanger aux vraies photos."""
    return DOSSIER_PHOTOS / "DEMO" if est_demo() else DOSSIER_PHOTOS


def chemin_photo(fichier: str) -> Path | None:
    nom = Path(fichier).name
    for dossier in (dossier_photos(), ANCIEN_DOSSIER_PHOTOS):
        if (dossier / nom).is_file():
            return dossier / nom
    return None


def ecrire_photo(chantier_id: str, contenu: bytes, extension: str) -> str:
    """Nomme la photo d'après le N° de chantier : CH-0001_2026-12-16_01.jpg."""
    dossier = dossier_photos()
    dossier.mkdir(parents=True, exist_ok=True)
    numero_chantier = re.sub(r"[^A-Za-z0-9-]", "", chantier_id)
    base = f"{numero_chantier}_{datetime.now():%Y-%m-%d}"
    numero = 1
    while True:
        nom = f"{base}_{numero:02d}{extension}"
        try:
            with open(dossier / nom, "xb") as f:  # "x" : n'écrase jamais une photo existante
                f.write(contenu)
            return nom
        except FileExistsError:
            numero += 1


def section_photos(data: dict, ident: str) -> None:
    st.subheader(f"Photos du projet {ident}")
    compteur = f"essai_{ident}"  # changer ce nombre vide l'appareil photo
    essai = st.session_state.get(compteur, 0)

    source = st.radio("Ajouter une photo", ["Prendre avec la caméra", "Importer un fichier"],
                      horizontal=True, key=f"source_{ident}")
    image = None
    if source == "Prendre avec la caméra":
        if st.toggle("Ouvrir la caméra", key=f"camera_on_{ident}"):
            image = st.camera_input("Cadrez, puis prenez la photo", key=f"camera_{ident}_{essai}")
    else:
        image = st.file_uploader("Choisir une image", ["jpg", "jpeg", "png"], key=f"import_{ident}_{essai}")
        if image:
            st.image(image, caption="Aperçu avant enregistrement", width=480)

    if image:
        st.info("Vérifiez la photo. Elle n'est pas encore enregistrée.")
        legende = st.text_input("Légende (facultatif)", key=f"legende_{ident}_{essai}")
        a, b = st.columns(2)
        if a.button("🗑️ Supprimer et reprendre", key=f"jeter_{ident}_{essai}", **PLEINE_LARGEUR):
            st.session_state[compteur] = essai + 1
            st.rerun()
        if b.button("✅ Enregistrer la photo", type="primary", key=f"garder_{ident}_{essai}", **PLEINE_LARGEUR):
            extension = ".png" if Path(image.name).suffix.lower() == ".png" else ".jpg"
            try:
                nom = ecrire_photo(ident, image.getvalue(), extension)
            except OSError as erreur:
                st.error(f"La photo n'a pas pu être enregistrée : {erreur}")
                return
            modifier(lambda d: ajouter(d, "photos", "PH", {"chantier_id": ident, "date": date.today(),
                                                           "fichier": nom, "legende": legende}) and ["photos"])
            st.session_state[compteur] = essai + 1
            flash(f"Photo enregistrée : {nom}")

    photos = data["photos"][data["photos"]["chantier_id"] == ident]
    st.markdown(f"**Photos enregistrées : {len(photos)}**")
    st.caption(f"Dossier : {dossier_photos()}")
    grille = st.columns(3)
    for i, (_, p) in enumerate(photos.iterrows()):
        with grille[i % 3]:
            chemin = chemin_photo(p["fichier"])
            if chemin:
                quand = f"{p['date']:%d/%m/%Y}" if pd.notna(p["date"]) else ""
                st.image(str(chemin), caption=" | ".join(x for x in (p["fichier"], quand, p["legende"]) if x),
                         **PLEINE_LARGEUR)
            else:
                st.warning(f"Fichier introuvable : {p['fichier']}")
            if st.checkbox("Supprimer cette photo", key=f"coche_{p['id']}"):
                if st.button("Confirmer la suppression", key=f"sup_{p['id']}"):
                    modifier(lambda d, pid=p["id"]: (supprimer(d, "photos", pid), ["photos"])[1])
                    if chemin:
                        chemin.unlink(missing_ok=True)
                    st.session_state.pop(f"coche_{p['id']}", None)
                    flash("Photo supprimée.")


# =============================================================================
# 11. PAGE : PAIEMENTS
# =============================================================================
def page_paiements() -> None:
    data = charger()
    entete_page("Paiements et recouvrement", "Encaissements et restes à payer")
    situ = situation_paiements(data)
    if situ.empty:
        st.info("Les paiements se suivent à partir des devis validés.")
        return

    a, b, c = st.columns(3)
    a.metric("Contrats TTC", court(situ["montant_ttc"].sum()), help=fcfa(situ["montant_ttc"].sum()), border=True)
    b.metric("Encaissé", court(situ["encaisse"].sum()), help=fcfa(situ["encaisse"].sum()), border=True)
    c.metric("Reste à payer", court(situ["reste"].sum()), help=fcfa(situ["reste"].sum()), border=True)

    retard = situ[situ["echu_impaye"] > 0].sort_values("jours_retard", ascending=False)
    if len(retard):
        st.error(f"{len(retard)} contrat(s) en retard de paiement, soit {fcfa(retard['echu_impaye'].sum())}.")

    t1, t2, t3, t4 = st.tabs(["Qui doit quoi", "Enregistrer un paiement", "Historique", "Prévision de trésorerie"])
    with t1:
        tableau(situ.sort_values(["echu_impaye", "reste"], ascending=False),
                montants=("montant_ttc", "encaisse", "reste", "echu_impaye"), devis_id="Devis", client="Client",
                telephone="Téléphone", montant_ttc="Montant TTC", encaisse="Encaissé", reste="Reste",
                echu_impaye="Échu impayé", jours_retard="Jours de retard")

    with t2:
        dus = situ[situ["reste"] > 0].set_index("devis_id")
        if dus.empty:
            st.success("Tous les contrats sont soldés.")
        else:
            ident = st.selectbox("Contrat", list(dus.index), key=cle("pa_contrat"),
                                 format_func=lambda i: f"{i} | {dus.at[i, 'client']} | reste {fcfa(dus.at[i, 'reste'])}")
            ech = data["echeances"][data["echeances"]["devis_id"] == ident].sort_values("date_echeance")
            tableau(ech, montants=("montant",), dates=("date_echeance",), libelle="Échéance",
                    montant="Montant", date_echeance="Date prévue")
            with st.form(cle("form_paiement")):
                a, b = st.columns(2)
                montant = a.number_input(f"Montant reçu ({DEVISE})", min_value=0, step=10000)
                quand = b.date_input("Date", date.today(), max_value=date.today(), format="DD/MM/YYYY")
                mode = a.selectbox("Mode", MODES_PAIEMENT)
                ref = b.text_input("Référence / n° de reçu", max_chars=60)
                sfa = situation_factures(data)
                cand = sfa[(sfa["devis_id"] == ident) & (sfa["statut"] != "Annulée") & (sfa["reste"] > 0.5)].set_index("id")
                fac = a.selectbox("Facture réglée (facultatif)", [""] + list(cand.index),
                                  format_func=lambda i: "Aucune (réparti sur les plus anciennes)" if i == "" else f"{cand.at[i, 'numero']} | reste {fcfa(cand.at[i, 'reste'])}")
                if st.form_submit_button("Enregistrer le paiement", type="primary"):
                    if montant <= 0:
                        st.error("Saisissez un montant.")
                    elif montant > dus.at[ident, "reste"] + 0.5:
                        st.error("Le montant dépasse le reste à payer.")
                    elif fac and montant > cand.at[fac, "reste"] + 0.5:
                        st.error("Le montant dépasse le reste dû sur cette facture.")
                    else:
                        modifier(lambda d: ajouter(d, "paiements", "PA", {"devis_id": ident, "date_paiement": quand, "montant": montant,
                                                   "mode": mode, "reference": nettoyer_saisie(espaces(ref), 60), "facture_id": fac}) and ["paiements"])
                        flash("Paiement enregistré.")

    with t3:
        hist = data["paiements"].sort_values("date_paiement", ascending=False)
        hist = hist.assign(facture=hist["facture_id"].map(data["factures"].set_index("id")["numero"]).fillna(""))
        tableau(hist, montants=("montant",), dates=("date_paiement",), id="N°", devis_id="Devis", facture="Facture",
                date_paiement="Date", montant="Montant", mode="Mode", reference="Référence")
        if not hist.empty:
            with st.expander("Corriger une erreur de saisie"):
                montants = hist.set_index("id")["montant"]
                pid = st.selectbox("Paiement à supprimer", list(montants.index),
                                   format_func=lambda i: f"{i} | {fcfa(montants[i])}", key=cle("sup_pa"))
                ok = st.checkbox("Je confirme la suppression", key=cle("confirme"))
                if st.button("Supprimer", disabled=not ok, key=cle("btn_sup_pa")):
                    modifier(lambda d: (supprimer(d, "paiements", pid), ["paiements"])[1])
                    flash("Paiement supprimé.")

    with t4:
        auj = pd.Timestamp(date.today())
        lignes = []
        for did, ech in data["echeances"].groupby("devis_id"):
            if did not in set(situ["devis_id"]):
                continue
            regle = situ.set_index("devis_id").at[did, "encaisse"]
            for _, e in ech.sort_values("date_echeance").iterrows():
                couvert = min(regle, e["montant"])  # les paiements soldent les plus anciennes d'abord
                regle -= couvert
                if e["montant"] - couvert > 0.5 and e["date_echeance"] >= auj:
                    lignes.append((e["date_echeance"].to_period("M"), e["montant"] - couvert))
        if not lignes:
            st.info("Aucune échéance à venir.")
            return
        prev = pd.DataFrame(lignes, columns=["mois", "montant"]).groupby("mois")["montant"].sum()
        prev = prev.reindex(pd.period_range(auj, periods=6, freq="M"), fill_value=0)
        fig = go.Figure(go.Bar(x=[m.strftime("%m/%Y") for m in prev.index], y=prev.values, marker_color=BLEU,
                               text=[court(v) for v in prev.values], textposition="outside", cliponaxis=False,
                               hovertemplate="%{x} : %{y:,.0f} " + DEVISE + "<extra></extra>"))
        fig.update_xaxes(type="category")
        graphique(fig, "Encaissements attendus sur 6 mois (échéanciers signés, hors impayés)")


# =============================================================================
# 12. PAGE : MARKETING & DATA SCIENCE
# =============================================================================
def page_marketing() -> None:
    data = charger()
    cl, dv, mk = data["clients"], data["devis"], data["marketing"]
    entete_page("Marketing et Data Science", "Acquisition, conversion et fidélisation")
    if dv.empty:
        st.info("Les analyses apparaîtront dès les premiers devis.")
        return
    t1, t2, t3, t4, t5 = st.tabs(["Acquisition", "Score des devis", "Segments clients", "Budget marketing", "Fidélisation"])

    with t1:
        src = performance(dv, cl, "source")
        g, d = st.columns(2)
        with g:
            barres_h(src["source"], src["ca_ht"], [court(v) for v in src["ca_ht"]], "CA signé HT par source")
        with d:
            conv = src.dropna(subset=["conversion"]).sort_values("conversion", ascending=False)
            barres_h(conv["source"], conv["conversion"], [f"{v:.0f} %" for v in conv["conversion"]],
                     "Taux de conversion par source", AQUA)
        g, d = st.columns(2)
        with g:
            etapes = ["Devis émis", "Devis tranchés", "Contrats signés"]
            valeurs = [len(dv), int((dv["statut"] != "En attente").sum()), int((dv["statut"] == "Validé").sum())]
            fig = go.Figure(go.Funnel(y=etapes, x=valeurs, marker_color=BLEU, textinfo="value+percent initial"))
            graphique(fig, "Entonnoir commercial")
        with d:
            motifs = dv[dv["statut"] == "Refusé"]["motif_refus"].replace("", "Non précisé").value_counts()
            barres_h(motifs.index, motifs.values, motifs.values, "Pourquoi perd-on des devis ?", ROUGE)
        st.markdown("**Rentabilité par type de projet**")
        tableau(performance(dv, cl, "type_projet"), montants=("ca_ht", "marge"), pourcents=("conversion",),
                type_projet="Type de projet", devis="Devis", signes="Signés", conversion="Conversion",
                ca_ht="CA signé HT", marge="Marge prévue")

    with t2:
        scores, auc, message = scorer_devis(dv, cl)
        if auc is not None:
            st.metric("Fiabilité du modèle (AUC en validation croisée)", f"{auc:.2f}",
                      help="0,50 = hasard ; 1,00 = parfait")
        if message:
            st.info(message)
        if scores is not None:
            st.metric("Portefeuille pondéré HT", court(scores["valeur_attendue"].sum()), border=True,
                      help="Somme des montants en attente multipliés par leur probabilité de signature")
            st.caption("Commencez les relances par le haut de la liste. Le score aide à prioriser, il ne décide pas.")
            tableau(scores, montants=("prix_ht", "valeur_attendue"), pourcents=("probabilite",),
                    dates=("date_devis",), id="Devis", objet="Objet", source="Source", date_devis="Émis le",
                    prix_ht="Montant HT", probabilite="Probabilité", valeur_attendue="Valeur attendue")

    with t3:
        seg = segmenter_clients(data)
        if seg.empty:
            st.info("La segmentation commence au premier contrat signé.")
        else:
            compte = seg["segment"].value_counts()
            barres_h(compte.index, compte.values, compte.values, "Clients par segment")
            st.caption("Grand compte : 25 % les plus gros montants, actifs depuis 12 mois. Fidèle : au moins "
                       "2 contrats. À relancer : aucun contrat depuis 9 mois.")
            tableau(seg, montants=("montant",), dates=("dernier",), nom="Client", telephone="Téléphone",
                    segment="Segment", contrats="Contrats", montant="CA HT", dernier="Dernier contrat")

    with t5:
        onglet_fidelisation(data)

    with t4:
        with st.form(cle("form_mk")):
            a, b, c = st.columns(3)
            quand = a.date_input("Date", date.today(), format="DD/MM/YYYY")
            ch_canal = champ_modalite(b, "Canal", "source", data, key="mk", form=True)
            montant = c.number_input(f"Dépense ({DEVISE})", min_value=0, step=5000)
            desc = st.text_input("Description")
            if st.form_submit_button("Ajouter la dépense") and montant > 0 and (source := valider_modalite(ch_canal)) is not None:
                modifier(lambda d: ajouter(d, "marketing", "MK", {"date": quand, "source": source,
                                           "montant": montant, "description": desc}) and ["marketing"])
                flash("Dépense ajoutée.")
        if mk.empty:
            st.info("Saisissez vos dépenses pour mesurer la rentabilité de chaque canal.")
            return
        # comparaison sur la même période : à partir de la première dépense saisie
        depuis = mk["date"].min()
        roi = mk.groupby("source")["montant"].sum().rename("depense").reset_index()
        roi = roi.merge(performance(dv[dv["date_devis"] >= depuis], cl, "source"), on="source", how="left").fillna(
            {"signes": 0, "ca_ht": 0, "marge": 0})
        roi["cout_contrat"] = roi["depense"] / roi["signes"].replace(0, np.nan)
        roi["cout_contrat"] = roi["cout_contrat"].map(lambda v: fcfa(v) if pd.notna(v) else "-")
        roi["roi"] = ((roi["marge"] - roi["depense"]) / roi["depense"]).map(lambda v: f"{v:.1f} x".replace(".", ","))
        st.markdown(f"**Retour par canal depuis le {depuis:%d/%m/%Y}**")
        tableau(roi, montants=("depense", "marge"), source="Canal", depense="Dépense", signes="Contrats",
                cout_contrat="Coût par contrat", marge="Marge prévue", roi="Retour net")
        st.caption("Retour net = (marge prévue - dépense) / dépense. Il repose sur la source déclarée par le client.")


# =============================================================================
# 10 bis. PLANNING DES CHANTIERS, RELANCES CLIENTS, FIDÉLISATION
# =============================================================================
def planning_gantt(ch: pd.DataFrame) -> None:
    vue = ch[ch["etat"] != "Terminé"].sort_values("date_debut").head(25)
    if vue.empty:
        st.info("Aucun projet en cours.")
        return
    couleurs = {"Dans les délais": BLEU, "À risque": JAUNE, "En retard": ROUGE, "À venir": GRIS}
    etiquettes = [f"{r['id']} · {r['nom'][:30]}" for _, r in vue.iterrows()]
    duree = (vue["date_fin_prevue"] - vue["date_debut"]).dt.total_seconds() * 1000
    teintes = [couleurs[e] for e in vue["etat"]]
    fig = go.Figure()
    fig.add_bar(y=etiquettes, x=duree, base=vue["date_debut"], orientation="h", marker=dict(color=teintes, opacity=.3),
                name="Prévu", customdata=np.stack([vue["responsable"], vue["etat"]], axis=-1),
                hovertemplate="%{y}<br>Responsable : %{customdata[0]}<br>État : %{customdata[1]}<extra>Prévu</extra>")
    fig.add_bar(y=etiquettes, x=duree * vue["avancement"].values / 100, base=vue["date_debut"], orientation="h", width=.38,
                marker=dict(color=teintes), name="Réalisé", text=[f"{a:.0f} %" for a in vue["avancement"]],
                textposition="inside", hovertemplate="%{y}<br>Avancement : %{text}<extra>Réalisé</extra>")
    auj = pd.Timestamp(date.today())
    fig.add_shape(type="line", x0=auj, x1=auj, y0=0, y1=1, yref="paper", line=dict(color="#f8fafc", dash="dot", width=1.5))
    fig.add_annotation(x=auj, y=1, yref="paper", text="Aujourd'hui", showarrow=False, yshift=10, font=dict(size=10))
    fig.update_layout(barmode="overlay")
    fig.update_yaxes(autorange="reversed")
    fig.update_xaxes(type="date")
    graphique(fig, "Planning des projets en cours (barre pleine = avancement réel)", 90 + 30 * len(vue))


def lien_whatsapp(telephone: str, message: str) -> str:
    chiffres = re.sub(r"\D", "", telephone)
    if len(chiffres) == 8:
        chiffres = INDICATIF_PAYS + chiffres
    return f"https://wa.me/{chiffres}?text={urllib.parse.quote(message)}" if chiffres else ""


def section_interactions(data: dict, ident: str, client: dict) -> None:
    """Journal des contacts d'un client : appels, visites, prochaine relance."""
    inter = data["interactions"]
    mes = inter[inter["client_id"] == ident].sort_values("date", ascending=False)
    with st.expander(f"Suivi des contacts ({len(mes)})", expanded=False):
        tableau(mes, dates=("date", "prochaine_action"), date="Date", type="Type", note="Note", prochaine_action="À refaire le")
        with st.form(cle(f"inter_{ident}")):
            a, b, c = st.columns(3)
            quand = a.date_input("Date du contact", date.today(), max_value=date.today(), format="DD/MM/YYYY")
            type_ = b.selectbox("Type", TYPES_INTERACTION)
            suite = c.date_input("Prochaine relance (facultatif)", value=None, format="DD/MM/YYYY")
            note = st.text_input("Note")
            if st.form_submit_button("Enregistrer le contact"):
                if not note.strip():
                    st.error("Écrivez une note.")
                else:
                    modifier(lambda d: ajouter(d, "interactions", "IN", {"client_id": ident, "date": quand, "type": type_,
                                                                      "note": note, "prochaine_action": suite}) and ["interactions"],
                             action=f"Contact enregistré pour {ident}")
                    flash("Contact enregistré.")
        lien = lien_whatsapp(client.get("telephone", ""), f"Bonjour {client.get('nom', '')}, ici {CABINET['nom']}.")
        if lien:
            st.link_button("Ouvrir WhatsApp", lien)


def onglet_relances(data: dict) -> None:
    auj = pd.Timestamp(date.today())
    inter, cl = data["interactions"], data["clients"].set_index("id")
    st.markdown("**Relances prévues**")
    if inter.empty:
        st.info("Aucun contact enregistré. Ajoutez-en depuis la fiche d'un client.")
    else:
        dernier = inter.sort_values("date").groupby("client_id").tail(1)
        a_faire = dernier[dernier["prochaine_action"].notna()].sort_values("prochaine_action").copy()
        a_faire["client"] = a_faire["client_id"].map(cl["nom"])
        a_faire["statut"] = np.where(a_faire["prochaine_action"] <= auj, "À faire maintenant", "Planifiée")
        tableau(a_faire, dates=("prochaine_action",), client="Client", prochaine_action="Date", statut="Statut", note="Dernier échange")
    st.markdown("**Clients sous contrat sans contact depuis 90 jours**")
    signes = data["devis"][data["devis"]["statut"] == "Validé"]["client_id"].unique()
    dernier_contact = inter.groupby("client_id")["date"].max() if not inter.empty else pd.Series(dtype="datetime64[ns]")
    lignes = []
    for cid in signes:
        d = dernier_contact.get(cid, pd.NaT)
        if pd.isna(d) or (auj - d).days > 90:
            lignes.append({"client": cl["nom"].get(cid, "?"), "telephone": cl["telephone"].get(cid, ""),
                           "dernier": d, "jours": int((auj - d).days) if pd.notna(d) else None})
    tableau(pd.DataFrame(lignes, columns=["client", "telephone", "dernier", "jours"]), dates=("dernier",),
            client="Client", telephone="Téléphone", dernier="Dernier contact", jours="Jours")


def onglet_fidelisation(data: dict) -> None:
    dv, cl = data["devis"], data["clients"]
    signes = dv[dv["statut"] == "Validé"].sort_values("date_decision").copy()
    if signes.empty:
        st.info("La fidélisation se mesure à partir des premiers contrats signés.")
        return
    auj = pd.Timestamp(date.today())
    par_client = signes.groupby("client_id").agg(contrats=("id", "count"), ca=("prix_ht", "sum"),
                                                 premier=("date_decision", "min"), dernier=("date_decision", "max"))
    recurrents = int((par_client["contrats"] >= 2).sum())
    ecarts = signes.groupby("client_id")["date_decision"].apply(lambda s: s.diff().dt.days.dropna()).dropna()
    # rétention : parmi les clients actifs il y a 12 à 24 mois, ceux qui ont encore signé dans les 12 derniers mois
    cohorte = signes[signes["date_decision"].between(auj - pd.DateOffset(months=24), auj - pd.DateOffset(months=12))]["client_id"].unique()
    revenus = signes[signes["date_decision"] > auj - pd.DateOffset(months=12)]["client_id"].unique()
    retention = (len(set(cohorte) & set(revenus)) / len(cohorte) * 100) if len(cohorte) >= 5 else None
    a, b, c, d = st.columns(4)
    a.metric("Clients avec contrat", len(par_client), border=True)
    b.metric("Clients récurrents", f"{recurrents / len(par_client) * 100:.0f} %", help="Au moins 2 contrats signés", border=True)
    c.metric("CA moyen par client", court(par_client["ca"].mean()), help=fcfa(par_client["ca"].mean()), border=True)
    d.metric("Rétention à 12 mois", f"{retention:.0f} %" if retention is not None else "-", border=True,
             help="Parmi les clients qui avaient signé il y a 12 à 24 mois, part de ceux qui ont encore signé depuis. Calculée à partir de 5 clients.")
    if len(ecarts):
        st.caption(f"Délai moyen entre deux contrats d'un même client : {ecarts.mean():.0f} jours.")
    signes["rang"] = signes.groupby("client_id").cumcount()
    signes["profil"] = np.where(signes["rang"] == 0, "Nouveaux clients", "Clients fidèles")
    signes["trimestre"] = signes["date_decision"].dt.to_period("Q").astype(str)
    pivot = signes.pivot_table(index="trimestre", columns="profil", values="prix_ht", aggfunc="sum", fill_value=0)
    fig = go.Figure()
    for profil, couleur in (("Nouveaux clients", BLEU), ("Clients fidèles", AQUA)):
        if profil in pivot:
            fig.add_bar(x=pivot.index, y=pivot[profil], name=profil, marker_color=couleur,
                        hovertemplate="%{x} : %{y:,.0f} " + DEVISE + "<extra>" + profil + "</extra>")
    fig.update_layout(barmode="stack")
    graphique(fig, "CA par trimestre : nouveaux clients et clients fidèles")
    top = par_client.sort_values("ca", ascending=False).head(10).join(cl.set_index("id")[["nom", "telephone"]])
    st.markdown("**10 meilleurs clients**")
    tableau(top, montants=("ca",), dates=("dernier",), nom="Client", telephone="Téléphone", contrats="Contrats", ca="CA HT", dernier="Dernier contrat")


# =============================================================================
# 11 bis. PAGE : FINANCE
# =============================================================================
def facture_pdf(f: pd.Series, devis: pd.Series, client: pd.Series) -> bytes:
    pdf = FPDF()
    pdf.add_page()

    def ligne(texte, taille=10, style="", h=6, align="L"):
        pdf.set_font("Helvetica", style, taille)
        pdf.multi_cell(0, h, lat(texte), align=align, new_x="LMARGIN", new_y="NEXT")

    ligne(CABINET["nom"], 16, "B", 8)
    ligne(f"{CABINET['adresse']}  |  {CABINET['telephone']}  |  {CABINET['email']}")
    if CABINET["ifu"]:
        ligne(f"IFU : {CABINET['ifu']}")
    pdf.ln(6)
    titre = {"Acompte": "FACTURE D'ACOMPTE", "Intermédiaire": "FACTURE INTERMÉDIAIRE", "Solde": "FACTURE DE SOLDE"}.get(f["type"], "FACTURE")
    ligne(f"{titre} N° {f['numero']}", 14, "B", 8, "R")
    ligne(f"Date d'émission : {f['date_emission']:%d/%m/%Y}", align="R")
    if pd.notna(f["date_echeance"]):
        ligne(f"Échéance de paiement : {f['date_echeance']:%d/%m/%Y}", align="R")
    if f["statut"] == "Annulée":
        ligne("FACTURE ANNULÉE", 12, "B", 8, "R")
    pdf.ln(4)
    ligne(f"Client : {client['nom']}", 11, "B")
    ligne(f"{client['ville']}  {client['telephone']}")
    pdf.ln(4)
    ligne(f"Contrat : {devis['id']} - {devis['objet']} ({devis['type_projet']})", 11)
    ligne(f"Nature : {f['type']}")
    pdf.ln(4)
    tva = float(f["montant_ttc"]) - float(f["montant_ht"])
    lignes = [("Montant hors taxes", f["montant_ht"], ""), (f"TVA ({float(f['tva_pct']):g} %)", tva, ""), ("TOTAL TTC", f["montant_ttc"], "B"),
              ("Déjà réglé", f["paye"], ""), ("RESTE À PAYER", f["reste"], "B")]
    for libelle, montant, style in lignes:
        pdf.set_font("Helvetica", style, 11)
        pdf.cell(120, 9, lat(libelle), border=1)
        pdf.cell(70, 9, lat(fcfa(montant)), border=1, align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(6)
    ligne(f"Statut de paiement : {f['statut_paiement']}", 10, "B")
    if f["notes"]:
        ligne(f"Notes : {f['notes']}")
    pdf.ln(4)
    ligne("Facture payable au plus tard à la date d'échéance indiquée.")
    return bytes(pdf.output())


def page_factures() -> None:
    data = charger()
    entete_page("Facturation", "Acomptes, situations intermédiaires, soldes et suivi des règlements", data)
    sf = situation_factures(data)
    actives = sf[sf["statut"] != "Annulée"]
    retard = actives[actives["statut_paiement"] == "En retard"]
    a, b, c, d = st.columns(4)
    a.metric("Facturé (TTC)", court(actives["montant_ttc"].sum()), help=fcfa(actives["montant_ttc"].sum()), border=True)
    b.metric("Réglé sur factures", court(actives["paye"].sum()), help=fcfa(actives["paye"].sum()), border=True)
    c.metric("Créance restante", court(actives["reste"].sum()), help="Reste dû sur les factures émises", border=True)
    d.metric("Échues impayées", court(retard["reste"].sum()), help=f"{len(retard)} facture(s)", border=True)
    admin_cond = autorise("projet.conditions_paiement")
    onglets = st.tabs(["À facturer", "Émettre une facture", "Registre", "Imprimer (PDF)"] + (["Conditions de paiement"] if admin_cond else []))
    t1, t2, t3, t4 = onglets[:4]
    dv = data["devis"].set_index("id")
    noms_cl = data["clients"].set_index("id")["nom"]

    def libelle_contrat(i):
        return f"{i} | {noms_cl.get(dv.at[i, 'client_id'], '?')} | {dv.at[i, 'objet']}"

    with t1:
        ea = echeances_a_facturer(data)
        st.markdown("**Échéances des contrats signés sans facture**")
        if ea.empty:
            st.success("Toutes les échéances ont été facturées.")
        else:
            ea = ea.assign(client=ea["devis_id"].map(dv["client_id"]).map(noms_cl).fillna("?"),
                           etat=np.where(ea["date_echeance"] < pd.Timestamp(date.today()), "Échue", "À venir"))
            tableau(ea, montants=("montant",), dates=("date_echeance",), devis_id="Contrat", client="Client", libelle="Échéance",
                    montant="Montant TTC", date_echeance="Prévue le", etat="État")
        st.markdown("**Reste à facturer par contrat**")
        raf = reste_a_facturer(data)
        cr = contrats_revises(data)
        if raf.empty:
            st.info("Aucun contrat signé.")
        else:
            fact = actives.groupby("devis_id")["montant_ttc"].sum()
            t = pd.DataFrame({"devis_id": raf.index, "client": [noms_cl.get(dv.at[i, "client_id"], "?") for i in raf.index],
                              "ttc": cr.loc[raf.index, "ttc_revise"].values, "facture": fact.reindex(raf.index).fillna(0.0).values,
                              "reste": raf.values})
            tableau(t[t["reste"] > 0.5].sort_values("reste", ascending=False), montants=("ttc", "facture", "reste"), devis_id="Contrat",
                    client="Client", ttc="Contrat TTC révisé", facture="Déjà facturé", reste="Reste à facturer")
        if len(retard):
            st.markdown("**Factures échues impayées**")
            tableau(retard.sort_values("jours_retard", ascending=False), montants=("montant_ttc", "reste"), dates=("date_echeance",), numero="Facture",
                    client="Client", montant_ttc="Montant TTC", reste="Reste dû", date_echeance="Échéance", jours_retard="Jours de retard")

    with t2:
        signes = data["devis"][data["devis"]["statut"] == "Validé"]
        if signes.empty:
            st.info("Il faut un contrat signé (devis validé) pour facturer.")
        else:
            mode = st.radio("Origine de la facture", ["Depuis une échéance du contrat", "Facture libre"], horizontal=True, key=cle("fa_mode"))
            raf = reste_a_facturer(data)
            eid, devis_id, type_, defaut = "", "", "Acompte", 0
            if mode.startswith("Depuis"):
                ea = echeances_a_facturer(data)
                if ea.empty:
                    st.success("Toutes les échéances ont déjà une facture.")
                else:
                    em = ea.set_index("id")
                    eid = st.selectbox("Échéance à facturer", list(em.index), key=cle("fa_ech"),
                                       format_func=lambda i: f"{em.at[i, 'libelle']} | {libelle_contrat(em.at[i, 'devis_id'])} | {fcfa(em.at[i, 'montant'])}")
                    devis_id, type_ = em.at[eid, "devis_id"], type_facture_depuis(em.at[eid, "libelle"])
                    defaut = int(min(em.at[eid, "montant"], float(raf.get(devis_id, 0.0))))
                    st.caption(f"Nature : {type_}")
            else:
                devis_id = st.selectbox("Contrat", list(signes["id"]), format_func=libelle_contrat, key=cle("fa_contrat"))
                type_ = st.selectbox("Nature de la facture", TYPES_FACTURE, key=cle("fa_type"))
                defaut = int(float(raf.get(devis_id, 0.0)))
                st.caption(f"Reste à facturer sur ce contrat : {fcfa(defaut)}")
            if devis_id:
                with st.form(cle(f"form_facture_{mode[:3]}_{eid}_{devis_id}")):
                    x, y = st.columns(2)
                    quand = x.date_input("Date d'émission", date.today(), max_value=date.today(), format="DD/MM/YYYY")
                    delai = y.number_input("Délai de paiement (jours)", min_value=0, max_value=180, value=30, step=5)
                    montant = x.number_input(f"Montant TTC ({DEVISE})", min_value=0, value=max(defaut, 0), step=10000)
                    notes = y.text_input("Notes (facultatif)", max_chars=200)
                    if st.form_submit_button("Émettre la facture", type="primary"):
                        res: dict = {}
                        echeance_fac = pd.Timestamp(quand) + pd.Timedelta(days=int(delai))
                        notes_ = nettoyer_saisie(espaces(notes), 200)

                        def emission(d):
                            err = controler_facture(d, devis_id, float(montant), quand, echeance_fac, eid)
                            if err:
                                res["err"] = err
                                return []
                            fid = emettre_facture(d, devis_id, type_, quand, echeance_fac, float(montant), eid, notes_)
                            res["num"] = d["factures"].set_index("id").at[fid, "numero"]
                            return ["factures"]
                        modifier(emission, action=f"Émission d'une facture de {fcfa(montant)} ({type_})", permission="factures.emettre")
                        if res.get("err"):
                            st.error(res["err"])
                        else:
                            flash(f"Facture {res['num']} émise.")

    with t3:
        if sf.empty:
            st.info("Aucune facture émise.")
        else:
            filtre = st.multiselect("Statut de paiement", ["À payer", "Partielle", "En retard", "Payée", "Annulée"], key=cle("fa_filtre"))
            vue = sf[sf["statut_paiement"].isin(filtre)] if filtre else sf
            tableau(vue.sort_values("date_emission", ascending=False), montants=("montant_ht", "montant_ttc", "paye", "reste"),
                    dates=("date_emission", "date_echeance"), numero="N°", date_emission="Émise le", client="Client", type="Nature",
                    montant_ht="HT", montant_ttc="TTC", paye="Réglé", reste="Reste dû", date_echeance="Échéance", statut_paiement="Statut")
            st.caption("Une facture émise ne se supprime pas : elle s'annule (son numéro n'est jamais réutilisé).")
            annulables = actives
            if len(annulables):
                with st.expander("Annuler une facture"):
                    am = annulables.set_index("id")
                    fid = st.selectbox("Facture", list(am.index), key=cle("fa_annul"),
                                       format_func=lambda i: f"{am.at[i, 'numero']} | {am.at[i, 'client']} | {fcfa(am.at[i, 'montant_ttc'])}")
                    motif = st.text_input("Motif de l'annulation", max_chars=120, key=cle("fa_motif"))
                    ok = st.checkbox("Je confirme l'annulation", key=cle("fa_ok"))
                    if st.button("Annuler la facture", disabled=not ok, key=cle("fa_btn")):
                        res = {}
                        motif_ = nettoyer_saisie(espaces(motif), 120)

                        def annuler(d):
                            if not motif_:
                                res["err"] = "Indiquez le motif de l'annulation."
                                return []
                            if (d["paiements"]["facture_id"] == fid).any():
                                res["err"] = "Des paiements sont rattachés à cette facture : supprimez-les ou rattachez-les ailleurs d'abord."
                                return []
                            ancien = d["factures"].set_index("id").at[fid, "notes"]
                            maj(d, "factures", fid, {"statut": "Annulée",
                                                     "notes": (ancien + " | " if ancien else "") + f"Annulée le {date.today():%d/%m/%Y} : {motif_}"})
                            return ["factures"]
                        modifier(annuler, action=f"Annulation de la facture {am.at[fid, 'numero']}", permission="factures.annuler")
                        if res.get("err"):
                            st.error(res["err"])
                        else:
                            flash("Facture annulée.")

    with t4:
        if sf.empty:
            st.info("Aucune facture à imprimer.")
        else:
            m = sf.set_index("id")
            fid = st.selectbox("Facture à imprimer", list(m.index), key=cle("fa_pdf"),
                               format_func=lambda i: f"{m.at[i, 'numero']} | {m.at[i, 'client']} | {fcfa(m.at[i, 'montant_ttc'])}")
            f = m.loc[fid]
            if f["devis_id"] in dv.index:
                dvr = dv.loc[f["devis_id"]].copy()
                dvr["id"] = f["devis_id"]
                cid = dvr["client_id"]
                clr = data["clients"].set_index("id").loc[cid] if cid in set(data["clients"]["id"]) else pd.Series({"nom": "?", "ville": "", "telephone": ""})
                st.download_button("Télécharger la facture (PDF)", facture_pdf(f, dvr, clr), file_name=f"{f['numero']}.pdf", mime="application/pdf", type="primary")
            else:
                st.warning("Le contrat de cette facture est introuvable.")
    if admin_cond:
        with onglets[4]:
            onglet_conditions_paiement(data, dv, noms_cl)


def onglet_conditions_paiement(data: dict, dv: pd.DataFrame, noms_cl: pd.Series) -> None:
    """Réservé à l'administrateur : pourcentages d'acompte / intermédiaire / solde négociés projet par projet."""
    st.markdown("**Fixer les conditions de paiement d'un projet après accord avec le client**")
    st.caption("Chaque client peut négocier ses propres pourcentages. Les échéances déjà facturées sont verrouillées ; les autres sont recalculées sur le montant TTC du contrat.")
    valides = dv[dv["statut"] == "Validé"]
    if valides.empty:
        st.info("Aucun contrat validé.")
        return
    ident = st.selectbox("Projet / contrat", list(valides.index), key=cle("cp_devis"),
                         format_func=lambda i: f"{i} | {noms_cl.get(valides.at[i, 'client_id'], '?')} | {valides.at[i, 'objet']}")
    ech = data["echeances"][data["echeances"]["devis_id"] == ident]
    total = float(valides.at[ident, "prix_ttc"])
    facturees = echeances_facturees(data, ident)
    st.write(f"Montant TTC du contrat : **{fcfa(total)}**. Conditions actuelles : {valides.at[ident, 'conditions_paiement'] or 'non renseignées'}")
    if len(ech):
        vue = ech.assign(pct=np.where(total > 0, ech["montant"] / (total or 1) * 100, 0.0),
                         etat=np.where(ech["id"].isin(facturees), "Facturée (verrouillée)", "Modifiable"))
        tableau(vue[["libelle", "date_echeance", "montant", "pct", "etat"]], montants=("montant",), dates=("date_echeance",), pourcents=("pct",),
                libelle="Échéance", date_echeance="Prévue le", montant="Montant TTC", pct="%", etat="État")
    par_defaut = {r["libelle"]: float(r["montant"]) / total * 100 if total else 0.0 for _, r in ech.iterrows()}
    a, b, c = st.columns(3)
    acompte = a.number_input("Acompte (%)", 0.0, 100.0, round(par_defaut.get("Acompte", float(PARAM["acompte"])), 1), step=5.0, format="%.1f", key=cle(f"cp_a_{ident}"))
    inter = b.number_input("Intermédiaire (%)", 0.0, 100.0, round(par_defaut.get("Situation intermédiaire", float(PARAM["intermediaire"])), 1), step=5.0, format="%.1f", key=cle(f"cp_i_{ident}"))
    c.metric("Solde à la réception", f"{100 - acompte - inter:g} %")
    a, b = st.columns([1, 2])
    accord = a.date_input("Accord conclu le", date.today(), key=cle(f"cp_date_{ident}"), format="DD/MM/YYYY")
    note = b.text_input("Note (facultatif)", key=cle(f"cp_note_{ident}"), max_chars=300, placeholder="Ex. : accord verbal confirmé par e-mail du client")
    if st.button("Enregistrer les conditions de paiement", type="primary", key=cle("cp_save")):
        resultat = {"err": ""}

        def appliquer(d):
            resultat["err"] = appliquer_conditions_paiement(d, ident, float(acompte), float(inter), accord, note)
            return [] if resultat["err"] else ["devis", "echeances"]
        modifier(appliquer, action=f"Conditions de paiement fixées pour {ident}", permission="projet.conditions_paiement")
        if resultat["err"]:
            st.error(resultat["err"])
        else:
            flash(f"Conditions enregistrées pour {ident} : {conditions_texte(acompte, inter)}.")


def page_finance() -> None:
    data = charger()
    entete_page("États financiers", "Cycle financier, dépenses, créances, trésorerie, budgets et rentabilité", data)
    auj = pd.Timestamp(date.today())
    ch = data["chantiers"]
    dd = depenses_detail(data)
    role = utilisateur_courant()["role"]
    t1, t2, t3, t4, t5, t6 = st.tabs(["Synthèse", "Dépenses", "Créances", "Trésorerie", "Budgets et engagements", "Rentabilité des projets"])

    with t1:
        cy = cycle_financier(data)
        st.markdown("**Cycle financier**")
        a, b, c, d = st.columns(4)
        a.metric("Devis signé (TTC)", court(cy["devis_signe"]), help="Devis au statut Validé", border=True)
        b.metric("Contrat engagé (TTC révisé)", court(cy["contrat_engage"]), help="Contrats signés dont le projet a démarré, avenants signés inclus", border=True)
        c.metric("Facture émise (TTC)", court(cy["facture_emise"]), help="Factures non annulées", border=True)
        d.metric("Encaissement reçu", court(cy["encaissement"]), help="Somme des paiements enregistrés", border=True)
        a, b, c, d = st.columns(4)
        a.metric("Créance restante", court(cy["creance_restante"]), help="Factures émises non encore réglées", border=True)
        b.metric("Reste à facturer", court(cy["reste_a_facturer"]), help="Contrats signés non encore facturés", border=True)
        c.metric("Dépense engagée (non payée)", court(cy["depense_engagee"]), help="Commandes passées, pas encore décaissées", border=True)
        d.metric("Dépense payée", court(cy["depense_payee"]), help="Sorties de caisse réelles", border=True)
        with st.expander("Définitions"):
            st.markdown(
                "- **Devis signé** : devis accepté par le client.\n"
                "- **Contrat engagé** : devis signé dont le projet a commencé (montant révisé par les avenants signés).\n"
                "- **Facture émise** : facture d'acompte, intermédiaire ou de solde non annulée.\n"
                "- **Encaissement reçu** : argent réellement reçu du client.\n"
                "- **Créance restante** : montant facturé et non encore payé.\n"
                "- **Dépense engagée** : achat ou sous-traitance commandé mais pas encore payé.\n"
                "- **Dépense payée** : sortie d'argent effective (à la date de paiement).\n\n"
                "Les dépenses d'un projet ne sont saisies qu'une fois (onglet Dépenses) : le total du projet est recalculé automatiquement.")
        mois = pd.period_range(end=auj.to_period("M"), periods=12, freq="M")
        fm = finance_mensuelle(data, mois)
        situ = situation_paiements(data)
        a, b, c, d = st.columns(4)
        a.metric("Encaissé (12 mois, TTC)", court(fm["encaisse"].sum()), help=fcfa(fm["encaisse"].sum()), border=True)
        b.metric("Dépenses payées (12 mois)", court(fm["depenses"].sum()), help=fcfa(fm["depenses"].sum()), border=True)
        c.metric("Résultat de trésorerie", court(fm["solde"].sum()), help="Encaissements TTC moins dépenses payées, sur 12 mois", border=True)
        d.metric("Reste à encaisser (contrats)", court(situ["reste"].sum()), help="Ce que les clients doivent encore sur les contrats, échéances à venir comprises", border=True)
        e = [m.strftime("%m/%Y") for m in mois]
        g1, g2 = st.columns([3, 2])
        with g1.container(border=True):
            fig = go.Figure()
            fig.add_bar(x=e, y=fm["encaisse"], name="Encaissements", marker_color=AQUA)
            fig.add_bar(x=e, y=-fm["depenses"], name="Dépenses payées", marker_color=JAUNE)
            fig.add_scatter(x=e, y=fm["cumul"], name="Solde cumulé", mode="lines+markers", line=dict(color=BLEU, width=3))
            fig.update_layout(barmode="relative")
            fig.update_xaxes(type="category", tickangle=-45)
            graphique(fig, f"Flux mensuels ({DEVISE})", 360)
        with g2.container(border=True):
            cat = dd[dd["date"] >= auj - pd.DateOffset(months=12)].groupby("categorie")["montant"].sum().sort_values(ascending=False)
            if cat.empty:
                st.info("Aucune dépense saisie.")
            else:
                fig = go.Figure(go.Pie(labels=cat.index, values=cat.values, hole=.62, marker=dict(colors=PALETTE, line=dict(color=CARTE, width=2)),
                                       textinfo="percent", sort=False))
                fig.add_annotation(text=f"<b>{court(cat.sum())}</b>", showarrow=False, font=dict(size=18))
                graphique(fig, "Dépenses par catégorie (12 mois)", 360, margin=dict(l=10, r=10, t=60, b=100), legend=dict(orientation="h", y=-0.02, yanchor="top", x=0.5, xanchor="center", font=dict(size=10)))

    with t2:
        noms = ch.set_index("id")["nom"] if not ch.empty else pd.Series(dtype=str)
        st.caption("Les dépenses ne sont saisies qu'ici : le total de chaque projet est calculé à partir de ces écritures (payées + engagées).")
        with st.form(cle("form_depense")):
            a, b, c = st.columns(3)
            quand = a.date_input("Date de la dépense", date.today(), max_value=date.today(), format="DD/MM/YYYY")
            lien = b.selectbox("Projet concerné", [""] + list(noms.index), format_func=lambda i: "Frais généraux du cabinet" if i == "" else f"{i} | {noms[i]}")
            categorie = c.selectbox("Catégorie", CATEGORIES_DEPENSE)
            a, b, c = st.columns(3)
            fournisseur = a.text_input("Fournisseur", max_chars=80)
            description = b.text_input("Description", max_chars=200)
            montant = c.number_input(f"Montant ({DEVISE})", min_value=0, step=10000)
            a, b, c = st.columns(3)
            statut = a.selectbox("Statut", ["Payée", "Engagée"], help="Engagée = commandée mais pas encore payée")
            date_pay = b.date_input("Date de paiement (si payée)", date.today(), max_value=date.today(), format="DD/MM/YYYY")
            date_ech = c.date_input("Échéance de paiement (si engagée)", date.today() + timedelta(days=30), format="DD/MM/YYYY")
            if st.form_submit_button("Enregistrer la dépense", type="primary"):
                if montant <= 0:
                    st.error("Saisissez un montant.")
                elif statut == "Payée" and date_pay < quand:
                    st.error("La date de paiement ne peut pas précéder la date de la dépense.")
                elif statut == "Engagée" and date_ech < quand:
                    st.error("L'échéance de paiement ne peut pas précéder la date de la dépense.")
                else:
                    ligne = {"date": quand, "chantier_id": lien, "categorie": categorie, "fournisseur": nettoyer_saisie(espaces(fournisseur), 80),
                             "description": nettoyer_saisie(espaces(description), 200), "montant": montant, "statut": statut,
                             "date_paiement": date_pay if statut == "Payée" else None, "date_echeance": date_ech if statut == "Engagée" else None}
                    modifier(lambda d: ajouter(d, "depenses", "DE", ligne) and ["depenses"], action=f"Dépense {statut.lower()} de {fcfa(montant)} ({categorie})")
                    flash("Dépense enregistrée.")
        f1, f2, f3 = st.columns(3)
        filtre = f1.multiselect("Catégories", CATEGORIES_DEPENSE)
        filtre_st = f2.multiselect("Statuts", STATUTS_DEPENSE)
        toutes = data["depenses"].assign(statut=dep_statut(data["depenses"]))
        vue = toutes[toutes["categorie"].isin(filtre)] if filtre else toutes
        vue = vue[vue["statut"].isin(filtre_st)] if filtre_st else vue
        vue = vue.assign(lieu=vue["chantier_id"].replace("", "Cabinet")).sort_values("date", ascending=False)
        f3.metric("Total affiché (hors annulées)", court(vue[vue["statut"] != "Annulée"]["montant"].sum()), help=fcfa(vue[vue["statut"] != "Annulée"]["montant"].sum()))
        tableau(vue.head(300), montants=("montant",), dates=("date", "date_paiement", "date_echeance"), id="N°", date="Date", lieu="Projet", categorie="Catégorie",
                fournisseur="Fournisseur", description="Description", montant="Montant", statut="Statut", date_paiement="Payée le", date_echeance="À payer avant", achat_ref="Achat")
        eng = dd[(dd["statut"] == "Engagée") & (dd["achat_ref"] == "")]
        with st.expander(f"Régler ou annuler un engagement ({len(eng)})"):
            st.caption("Les engagements issus d'un bon de commande ou d'une facture fournisseur se règlent dans Achats > Dettes et règlements.")
            if eng.empty:
                st.caption("Aucun engagement en attente de paiement.")
            else:
                me = eng.set_index("id")
                eid = st.selectbox("Engagement", list(me.index), key=cle("eng_sel"),
                                   format_func=lambda i: f"{i} | {me.at[i, 'date']:%d/%m/%Y} | {fcfa(me.at[i, 'montant'])} | {me.at[i, 'categorie']} | {me.at[i, 'fournisseur'] or me.at[i, 'description']}")
                mini = min(me.at[eid, "date"].date(), date.today())
                quand_p = st.date_input("Date de paiement", date.today(), min_value=mini, max_value=date.today(), format="DD/MM/YYYY", key=cle(f"eng_date_{eid}"))
                x, y = st.columns(2)
                if x.button("Marquer comme payée", type="primary", key=cle("eng_pay")):
                    res: dict = {}

                    def payer(d):
                        ligne = d["depenses"][d["depenses"]["id"] == eid]
                        if ligne.empty or dep_statut(ligne).iloc[0] != "Engagée":
                            res["err"] = "Cet engagement n'est plus en attente."
                            return []
                        maj(d, "depenses", eid, {"statut": "Payée", "date_paiement": quand_p})
                        return ["depenses"]
                    modifier(payer, action=f"Engagement {eid} payé")
                    if res.get("err"):
                        st.error(res["err"])
                    else:
                        flash("Engagement payé.")
                ok_a = y.checkbox("Confirmer l'annulation", key=cle("eng_ok"))
                if y.button("Annuler l'engagement", disabled=not ok_a, key=cle("eng_cancel")):
                    res = {}

                    def annuler_eng(d):
                        ligne = d["depenses"][d["depenses"]["id"] == eid]
                        if ligne.empty or dep_statut(ligne).iloc[0] != "Engagée":
                            res["err"] = "Cet engagement n'est plus en attente."
                            return []
                        maj(d, "depenses", eid, {"statut": "Annulée"})
                        return ["depenses"]
                    modifier(annuler_eng, action=f"Engagement {eid} annulé")
                    if res.get("err"):
                        st.error(res["err"])
                    else:
                        flash("Engagement annulé.")
        vue_sup = vue[vue["achat_ref"] == ""]
        if not vue_sup.empty:
            with st.expander("Corriger une erreur de saisie"):
                m = vue_sup.set_index("id")
                did = st.selectbox("Dépense à supprimer", list(m.index), format_func=lambda i: f"{i} | {m.at[i, 'date']:%d/%m/%Y} | {fcfa(m.at[i, 'montant'])} | {m.at[i, 'categorie']} | {m.at[i, 'statut']}", key=cle("sup_dep"))
                if st.checkbox("Je confirme la suppression", key=cle("conf_dep")) and st.button("Supprimer la dépense", key=cle("btn_dep")):
                    modifier(lambda d: (supprimer(d, "depenses", did), ["depenses"])[1], action=f"Suppression de la dépense {did}")
                    flash("Dépense supprimée.")

    with t3:
        cr = creances_agees(data)
        sfi = situation_factures(data)
        fr_ret = sfi[sfi["statut_paiement"] == "En retard"]
        if cr.empty and fr_ret.empty:
            st.success("Aucune créance en retard.")
        if not cr.empty:
            par_tranche = cr.groupby("tranche")["restant"].sum().reindex(TRANCHES_AGE, fill_value=0)
            a, b = st.columns([2, 3])
            a.metric("Échéances en retard", court(cr["restant"].sum()), help=fcfa(cr["restant"].sum()), border=True)
            a.metric("Clients concernés", cr["client"].nunique(), border=True)
            with b.container(border=True):
                fig = go.Figure(go.Bar(x=par_tranche.index, y=par_tranche.values, marker_color=[JAUNE, "#f97316", ROUGE, "#991b1b"],
                                       text=[court(v) for v in par_tranche.values], textposition="outside", cliponaxis=False))
                fig.update_yaxes(visible=False)
                graphique(fig, "Créances en retard par ancienneté", 280)
            tableau(cr.sort_values("jours", ascending=False), montants=("restant",), dates=("date_echeance",), client="Client",
                    telephone="Téléphone", objet="Contrat", libelle="Échéance", date_echeance="Prévue le", restant="Reste dû", jours="Jours de retard")
            st.markdown("**Relancer par WhatsApp (les 8 plus anciennes)**")
            for i, (_, r) in enumerate(cr.sort_values("jours", ascending=False).head(8).iterrows()):
                msg = (f"Bonjour {r['client']}, ici {CABINET['nom']}. Nous vous rappelons que l'échéance « {r['libelle']} » "
                       f"du contrat {r['objet']} ({fcfa(r['restant'])}) était prévue le {r['date_echeance']:%d/%m/%Y}. Merci de votre règlement.")
                lien = lien_whatsapp(r["telephone"], msg)
                x, y = st.columns([4, 1])
                x.write(f"**{r['client']}** : {fcfa(r['restant'])} ({int(r['jours'])} jours)")
                if lien:
                    y.link_button("WhatsApp", lien)
        if not fr_ret.empty:
            st.markdown("**Factures échues impayées**")
            tableau(fr_ret.sort_values("jours_retard", ascending=False), montants=("reste",), dates=("date_echeance",), numero="Facture", client="Client",
                    reste="Reste dû", date_echeance="Échéance", jours_retard="Jours de retard")

    with t4:
        hist = tresorerie_mensuelle(data)
        pt = prevision_tresorerie(data)
        solde0, d0 = treso_parametres(data)
        st.markdown("**Situation de trésorerie**")
        a, b, c, d = st.columns(4)
        a.metric(f"Solde initial au {d0:%d/%m/%Y}", court(solde0), help=fcfa(solde0), border=True)
        b.metric("Entrées depuis cette date", court(hist["entrees"].sum()), help=fcfa(hist["entrees"].sum()), border=True)
        c.metric("Sorties depuis cette date", court(hist["sorties"].sum()), help=fcfa(hist["sorties"].sum()), border=True)
        d.metric("Solde final (aujourd'hui)", court(pt["solde_actuel"]), help=fcfa(pt["solde_actuel"]), border=True)
        if role in ("Administrateur", "Comptable"):
            with st.expander("Définir le solde de trésorerie initial"):
                with st.form(cle("form_treso")):
                    x, y = st.columns(2)
                    nv_solde = x.number_input(f"Solde en caisse et en banque ({DEVISE})", min_value=-10**12, max_value=10**12, value=int(solde0), step=100000)
                    nv_date = y.date_input("À la date du", d0.date(), max_value=date.today(), format="DD/MM/YYYY")
                    st.caption("Les encaissements et les paiements datés d'avant cette date ne sont pas comptés dans la trésorerie.")
                    if st.form_submit_button("Enregistrer", type="primary"):
                        modifier(lambda d_: enregistrer_parametres(d_, {"treso_solde_initial": str(int(nv_solde)), "treso_date_initiale": f"{nv_date:%Y-%m-%d}"}),
                                 action="Solde de trésorerie initial modifié", ignorer_droits=True, permission="tresorerie.parametrer")
                        flash("Solde initial enregistré.")
        mois12 = hist.tail(12)
        e = [m.strftime("%m/%Y") for m in mois12.index]
        with st.container(border=True):
            fig = go.Figure()
            fig.add_bar(x=e, y=mois12["entrees"], name="Entrées", marker_color=AQUA)
            fig.add_bar(x=e, y=-mois12["sorties"], name="Sorties", marker_color=JAUNE)
            fig.add_scatter(x=e, y=mois12["solde_fin"], name="Solde final", mode="lines+markers", line=dict(color=BLEU, width=3))
            fig.update_layout(barmode="relative")
            fig.update_xaxes(type="category", tickangle=-45)
            graphique(fig, f"Trésorerie réalisée ({DEVISE})", 340)
        tb = mois12.reset_index().rename(columns={"index": "mois"})
        tb["mois"] = tb["mois"].astype(str)
        tableau(tb.iloc[::-1], montants=("solde_debut", "entrees", "sorties", "solde_fin"), mois="Mois", solde_debut="Solde initial du mois",
                entrees="Entrées", sorties="Sorties", solde_fin="Solde final du mois")
        st.markdown("**Prévision à 6 mois et besoin de financement**")
        p = pt["table"]
        a, b, c, d = st.columns(4)
        a.metric("Entrées prévues (6 mois)", court(p["entrees"].sum()), help="Échéances restant dues (retards attendus ce mois)", border=True)
        b.metric("Sorties prévues (6 mois)", court(p["sorties"].sum()), help=f"Rythme récent {fcfa(pt['rythme'])} par mois, ou engagements connus s'ils sont plus élevés", border=True)
        c.metric("Solde projeté (fin)", court(p["solde"].iloc[-1]), help=fcfa(p["solde"].iloc[-1]), border=True)
        d.metric("Besoin de financement", court(pt["besoin"]), help="Creux du solde projeté, s'il est négatif", border=True)
        if pt["besoin"] > 0:
            st.error(f"Le solde devient négatif dès {pt['premier_mois_negatif']:%m/%Y} : prévoir un financement de {fcfa(pt['besoin'])}.")
        else:
            st.success("Aucun besoin de financement sur les 6 prochains mois.")
        e2 = [m.strftime("%m/%Y") for m in p.index]
        with st.container(border=True):
            fig = go.Figure()
            fig.add_bar(x=e2, y=p["entrees"], name="Entrées prévues", marker_color=AQUA)
            fig.add_bar(x=e2, y=-p["sorties"], name="Sorties prévues", marker_color=JAUNE)
            fig.add_scatter(x=e2, y=p["solde"], name="Solde projeté", mode="lines+markers", line=dict(color=BLEU, width=3))
            fig.update_layout(barmode="relative")
            fig.update_xaxes(type="category")
            graphique(fig, f"Trésorerie prévisionnelle ({DEVISE})", 340)
        st.caption("Hypothèses : entrées = échéanciers signés non payés ; sorties = rythme des 3 derniers mois, ou engagements non payés connus s'ils sont supérieurs. "
                   "Les nouveaux contrats ne sont pas inclus.")

    with t5:
        bc = budgets_chantiers(data)
        if bc.empty:
            st.info("Aucun projet.")
        else:
            a, b, c = st.columns(3)
            a.metric("Budget initial", court(bc["budget_initial"].sum()), help=fcfa(bc["budget_initial"].sum()), border=True)
            b.metric("Budget révisé", court(bc["budget_revise"].sum()), help="Coût de revient du devis + avenants signés", border=True)
            c.metric("Dépenses réalisées (payées)", court(bc["payees"].sum()), help=fcfa(bc["payees"].sum()), border=True)
            a, b, c = st.columns(3)
            a.metric("Engagements non payés", court(bc["engagees"].sum()), help=fcfa(bc["engagees"].sum()), border=True)
            b.metric("Reste à engager", court(bc["reste_a_engager"].sum()), help="Budget révisé - payé - engagé, par projet (jamais négatif)", border=True)
            c.metric("Projets en dépassement", int((bc["ecart_budget"] < -0.5).sum()), border=True)
            seul_cours = st.checkbox("Projets en cours seulement", value=True, key=cle("bud_cours"))
            vue = bc[bc["etat"] != "Terminé"] if seul_cours else bc
            tableau(vue.sort_values("ecart_budget"), montants=("budget_initial", "budget_revise", "payees", "engagees", "reste_a_engager", "ecart_budget"),
                    pourcents=("avancement",), id="N°", nom="Projet", avancement="Avancement", budget_initial="Budget initial", budget_revise="Budget révisé",
                    payees="Payé", engagees="Engagé non payé", reste_a_engager="Reste à engager", ecart_budget="Écart budgétaire")
            st.caption("Écart budgétaire = budget révisé - payé - engagé. Négatif : le projet dépasse son budget.")

    with t6:
        r = rentabilite_chantiers(data)
        if r.empty:
            st.info("Aucun projet.")
        else:
            finis = r[r["avancement"] >= 100]
            cours = r[r["avancement"] < 100]
            a, b, c, d = st.columns(4)
            a.metric("Marge réelle (terminés)", court(finis["marge_reelle"].sum()), f"{(finis['marge_reelle'].sum() - finis['marge_prevue'].sum()) / 1e6:+.1f} M vs prévu".replace(".", ","), border=True)
            b.metric("Marge réelle à ce jour (en cours)", court(cours["marge_reelle"].sum()), help="Revenus HT réalisés à l'avancement - coûts réels constatés", border=True)
            c.metric("Marge estimée à terminaison (en cours)", court(cours["marge_estimee"].sum()), help="Contrat HT - coût final estimé", border=True)
            d.metric("Projets en dépassement", int((cours["ecart"] < 0).sum()), border=True)
            st.caption("Marge réelle = revenus HT réalisés (contrat HT révisé x avancement) - coûts réels constatés (payés + engagés). "
                       "Coûts prévus = budget révisé ; coûts constatés = écritures de dépenses ; coût final estimé = dépenses / avancement dès 10 % d'avancement.")
            vue = r.assign(marge_pct=r["marge_estimee_pct"].map(lambda v: f"{v:.1f} %".replace(".", ",")))
            onglet = st.radio("Projets", ["En cours", "Terminés"], horizontal=True, key=cle("rent_vue"))
            vue = vue[vue["avancement"] < 100] if onglet == "En cours" else vue[vue["avancement"] >= 100]
            tableau(vue.sort_values("ecart"), montants=("contrat_ht", "budget", "depenses", "revenus_realises", "marge_reelle", "cout_final_estime", "marge_estimee", "ecart"),
                    pourcents=("avancement",), id="N°", nom="Projet", avancement="Avancement", contrat_ht="Contrat HT révisé", budget="Coûts prévus (budget révisé)",
                    depenses="Coûts réels constatés", revenus_realises="Revenus HT réalisés", marge_reelle="Marge réelle", cout_final_estime="Coût final estimé",
                    marge_estimee="Marge estimée", marge_pct="Marge estimée %", ecart="Écart à l'avancement", etat="État")


# =============================================================================
# 12 bis. PAGE : PRÉVISIONS (DATA SCIENCE)
# =============================================================================
def courbe_prevision(titre: str, serie: pd.Series, p: pd.DataFrame | None) -> None:
    fig = go.Figure()
    x_hist = [m.strftime("%m/%Y") for m in serie.index]
    fig.add_bar(x=x_hist, y=serie.values, name="Réel", marker_color=BLEU, opacity=.85)
    if p is not None:
        futur = pd.period_range(serie.index[-1] + 1, periods=len(p), freq="M")
        x_fut = [m.strftime("%m/%Y") for m in futur]
        fig.add_scatter(x=x_fut + x_fut[::-1], y=list(p["haut"]) + list(p["bas"])[::-1], fill="toself", mode="lines",
                        fillcolor="rgba(245,158,11,.18)", line=dict(width=0), name="Fourchette probable (80 %)", hoverinfo="skip")
        fig.add_scatter(x=x_fut, y=p["prevu"], name="Prévision", mode="lines+markers", line=dict(color=JAUNE, width=3, dash="dot"))
    fig.update_xaxes(type="category", tickangle=-45)
    graphique(fig, titre, 360)


def page_prevision() -> None:
    data = charger()
    entete_page("Prévisions et analyses", "Tendances, prévisions de ventes et de trésorerie", data)
    dv, cl = data["devis"], data["clients"]
    auj = pd.Timestamp(date.today())
    if dv[dv["statut"] == "Validé"].empty:
        st.info("Les prévisions apparaissent dès que des contrats sont signés sur plusieurs mois.")
        return
    t1, t2, t3 = st.tabs(["Prévision des ventes", "Trésorerie à 6 mois", "Analyses de performance"])
    debut = min(dv["date_devis"].min(), auj).to_period("M")
    mois = pd.period_range(debut, auj.to_period("M") - 2, freq="M")  # mois en cours et précédent exclus : décisions encore en cours
    signes = dv[dv["statut"] == "Validé"]

    with t1:
        if len(mois) < 6:
            st.info("Il faut au moins 6 mois complets d'historique pour prévoir.")
        else:
            ca_m = serie_mensuelle(signes, "date_decision", mois, "prix_ht")
            enc_m = serie_mensuelle(data["paiements"], "date_paiement", mois, "montant")
            pc, pe = prevoir(ca_m), prevoir(enc_m)
            a, b, c, d = st.columns(4)
            a.metric("CA signé prévu (3 mois)", court(pc["prevu"].head(3).sum()), border=True, help="Somme des 3 prochains mois de la tendance")
            b.metric("Encaissements prévus (3 mois)", court(pe["prevu"].head(3).sum()), border=True)
            r3, p3 = ca_m.tail(3).sum(), ca_m.iloc[-6:-3].sum()
            c.metric("Tendance du CA (3 mois)", f"{variation(r3, p3):+.0f} %" if variation(r3, p3) is not None else "-", help="3 derniers mois contre les 3 précédents", border=True)
            scores, auc, _ = scorer_devis(dv, cl)
            d.metric("Portefeuille de devis pondéré", court(scores["valeur_attendue"].sum()) if scores is not None else "-", border=True,
                     help="Montant des devis en attente multiplié par leur probabilité de signature")
            courbe_prevision(f"CA signé HT par mois et prévision ({DEVISE})", ca_m, pc)
            courbe_prevision(f"Encaissements TTC par mois et prévision ({DEVISE})", enc_m, pe)
            err = erreur_prevision(ca_m)
            st.caption("Méthode : tendance linéaire sur les 12 derniers mois, avec une fourchette à 80 %. "
                       + (f"Test à l'aveugle sur les 3 derniers mois : erreur de {err:.0f} % en cumul. " if err is not None else "")
                       + "Les 2 derniers mois sont exclus (décisions clients encore en cours). C'est une estimation indicative : elle ne connaît ni les saisons, ni vos futurs appels d'offres.")
            if len(mois) >= 24:
                saison = ca_m.groupby(ca_m.index.month).mean()
                fig = go.Figure(go.Bar(x=[MOIS_COURTS[m - 1] for m in saison.index], y=saison.values, marker_color=VIOLET))
                graphique(fig, "Saisonnalité : CA moyen par mois de l'année", 300)

    with t2:
        eo = echeances_ouvertes(data)
        horizon = pd.period_range(auj.to_period("M"), periods=6, freq="M")
        entrees = pd.Series(0.0, index=horizon)
        if not eo.empty:
            ech = eo.assign(mois=eo["date_echeance"].dt.to_period("M").clip(lower=horizon[0]))  # les retards sont attendus dès ce mois
            entrees = ech.groupby("mois")["restant"].sum().reindex(horizon, fill_value=0)
        recents = pd.period_range(end=auj.to_period("M") - 1, periods=3, freq="M")
        depenses_moy = serie_mensuelle(depenses_caisse(data), "date", recents, "montant").mean() if len(recents) else 0
        solde = entrees - depenses_moy
        a, b, c = st.columns(3)
        a.metric("Encaissements attendus (6 mois)", court(entrees.sum()), help="Échéanciers signés non encore payés, retards compris", border=True)
        b.metric("Dépenses estimées (6 mois)", court(depenses_moy * 6), help=f"Moyenne des 3 derniers mois ({fcfa(depenses_moy)}) x 6", border=True)
        c.metric("Solde projeté", court(solde.sum()), border=True)
        e = [m.strftime("%m/%Y") for m in horizon]
        fig = go.Figure()
        fig.add_bar(x=e, y=entrees.values, name="Encaissements attendus", marker_color=AQUA)
        fig.add_bar(x=e, y=[-depenses_moy] * len(e), name="Dépenses estimées", marker_color=JAUNE)
        fig.add_scatter(x=e, y=solde.cumsum(), name="Solde cumulé", mode="lines+markers", line=dict(color=BLEU, width=3))
        fig.update_layout(barmode="relative")
        graphique(fig, f"Trésorerie prévisionnelle ({DEVISE})", 360)
        st.caption("Les encaissements viennent des échéanciers déjà signés, pas d'une tendance. Les nouveaux contrats ne sont pas inclus.")

    with t3:
        g1, g2 = st.columns(2)
        tranche = dv[dv["statut"] != "En attente"].copy()
        tranche["cycle"] = (tranche["date_decision"] - tranche["date_devis"]).dt.days
        with g1:
            if tranche.empty:
                st.info("Pas encore de devis tranchés.")
            else:
                cyc = tranche.groupby("type_projet")["cycle"].mean().sort_values()
                barres_h(cyc.index, cyc.values, [f"{v:.0f} j" for v in cyc.values], "Délai moyen de décision du client, par type de projet", CYAN)
        with g2:
            ch = suivi_chantiers(data)
            finis = ch[ch["avancement"] >= 100].copy()
            if finis.empty:
                st.info("Pas encore de projet terminé.")
            else:
                finis["ecart"] = (finis["date_fin_reelle"] - finis["date_fin_prevue"]).dt.days
                par_resp = finis.groupby("responsable")["ecart"].mean().sort_values()
                barres_h(par_resp.index, par_resp.values, [f"{v:+.0f} j" for v in par_resp.values], "Écart moyen de livraison par responsable (+ = retard)", JAUNE)
        perf = performance(dv, cl, "type_projet")
        perf["marge_pct"] = (perf["marge"] / perf["ca_ht"].replace(0, np.nan) * 100).round(1)
        st.markdown("**Marge par type de projet**")
        tableau(perf, montants=("ca_ht", "marge"), pourcents=("conversion",), type_projet="Type de projet", signes="Signés",
                conversion="Conversion", ca_ht="CA signé HT", marge="Marge prévue", marge_pct="Marge %")


# =============================================================================
# 12 ter. RAPPORTS PDF ET EXCEL
# =============================================================================
def lat(x) -> str:
    x = str(x).replace("’", "'").replace("œ", "oe").replace("–", "-").replace("—", "-").replace("\u202f", " ").replace("\xa0", " ")
    return x.encode("latin-1", "replace").decode("latin-1")


class RapportPDF(FPDF):
    def __init__(self, titre: str):
        super().__init__()
        self.titre = titre
        self.set_auto_page_break(True, 16)
        self.alias_nb_pages()

    def header(self):
        self.set_fill_color(17, 26, 46)
        self.rect(0, 0, 210, 22, "F")
        self.set_text_color(255, 255, 255)
        self.set_font("Helvetica", "B", 13)
        self.set_xy(10, 6)
        self.cell(0, 6, lat(CABINET["nom"]))
        self.set_font("Helvetica", "", 8)
        self.set_xy(10, 13)
        self.cell(0, 5, lat(f"{CABINET['adresse']}  |  {CABINET['telephone']}  |  {CABINET['email']}"))
        self.set_text_color(0, 0, 0)
        self.set_y(28)

    def footer(self):
        self.set_y(-12)
        self.set_font("Helvetica", "", 8)
        self.set_text_color(120, 120, 120)
        self.cell(0, 6, lat(f"{self.titre}  -  page {self.page_no()}/{{nb}}"), align="C")

    def titre_section(self, texte: str):
        self.ln(3)
        self.set_font("Helvetica", "B", 11)
        self.set_text_color(37, 99, 235)
        self.cell(0, 7, lat(texte), new_x="LMARGIN", new_y="NEXT")
        self.set_draw_color(37, 99, 235)
        self.line(10, self.get_y(), 200, self.get_y())
        self.set_text_color(0, 0, 0)
        self.ln(2)

    def cartes(self, paires: list[tuple[str, str]], par_ligne: int = 3):
        largeur = 190 / par_ligne
        for i, (lib, val) in enumerate(paires):
            if i % par_ligne == 0:
                if i:
                    self.ln(19)
                y0 = self.get_y()
            x = 10 + (i % par_ligne) * largeur
            self.set_fill_color(241, 245, 249)
            self.rect(x + 1, y0, largeur - 2, 17, "F")
            self.set_xy(x + 3, y0 + 2)
            self.set_font("Helvetica", "", 7.5)
            self.set_text_color(100, 116, 139)
            self.cell(largeur - 6, 4, lat(lib.upper()))
            self.set_xy(x + 3, y0 + 7)
            self.set_font("Helvetica", "B", 11)
            self.set_text_color(15, 23, 42)
            self.cell(largeur - 6, 7, lat(val))
        self.set_text_color(0, 0, 0)
        self.set_y(y0 + 21)

    def table(self, entetes: list[str], lignes: list[list], largeurs: list[float], alignements: str | None = None):
        alignements = alignements or "L" * len(entetes)
        self.set_font("Helvetica", "B", 8)
        self.set_fill_color(226, 232, 240)
        for h, w, a in zip(entetes, largeurs, alignements):
            self.cell(w, 7, lat(h), border=0, align=a, fill=True)
        self.ln(7)
        self.set_font("Helvetica", "", 8)
        if not lignes:
            self.cell(0, 7, "Aucune donnee.", new_x="LMARGIN", new_y="NEXT")
        for r in lignes:
            for v, w, a in zip(r, largeurs, alignements):
                texte = lat(v)
                while self.get_string_width(texte) > w - 2 and len(texte) > 3:
                    texte = texte[:-2]
                self.cell(w, 6, texte, border="B", align=a)
            self.ln(6)

    def barres(self, etiquettes: list[str], series: dict[str, list[float]], couleurs: list[tuple], hauteur: float = 45):
        x0, y0, largeur = 18, self.get_y() + 2, 180
        maxi = max([max(v) for v in series.values()] + [1])
        n, k = len(etiquettes), len(series)
        pas = largeur / n
        for i, lib in enumerate(etiquettes):
            for j, (nom, vals) in enumerate(series.items()):
                h = vals[i] / maxi * hauteur
                self.set_fill_color(*couleurs[j])
                self.rect(x0 + i * pas + j * (pas * .8 / k) + pas * .1, y0 + hauteur - h, pas * .8 / k, h, "F")
            self.set_font("Helvetica", "", 6)
            self.set_xy(x0 + i * pas, y0 + hauteur + 1)
            self.cell(pas, 4, lat(lib), align="C")
        self.set_font("Helvetica", "", 7)
        self.set_xy(x0, y0 + hauteur + 6)
        for j, nom in enumerate(series):
            self.set_fill_color(*couleurs[j])
            self.rect(self.get_x(), self.get_y() + 1, 3, 3, "F")
            self.set_x(self.get_x() + 4)
            self.cell(32, 5, lat(nom))
        self.set_y(y0 + hauteur + 14)


def indicateurs_mois(data: dict, periode: pd.Period) -> dict:
    du, au = periode.start_time, periode.end_time
    dv = data["devis"]
    signes = dv[(dv["statut"] == "Validé") & dv["date_decision"].between(du, au)]
    refuses = dv[(dv["statut"] == "Refusé") & dv["date_decision"].between(du, au)]
    emis = dv[dv["date_devis"].between(du, au)]
    pai = data["paiements"][data["paiements"]["date_paiement"].between(du, au)]
    caisse = depenses_caisse(data)
    dep = caisse[caisse["date"].between(du, au)]
    tr = len(signes) + len(refuses)
    return {"signes": signes, "refuses": refuses, "emis": emis, "paiements": pai, "depenses": dep,
            "ca": signes["prix_ht"].sum(), "marge": signes["prix_ht"].sum() - signes["cout_revient"].sum(),
            "encaisse": pai["montant"].sum(), "dep": dep["montant"].sum(),
            "conversion": (len(signes) / tr * 100) if tr else None}


def rapport_mensuel_pdf(data: dict, periode: pd.Period) -> bytes:
    k = indicateurs_mois(data, periode)
    auj = pd.Timestamp(date.today())
    pdf = RapportPDF(f"Rapport mensuel {nom_mois(periode)}")
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 9, lat(f"Rapport d'activite - {nom_mois(periode)}"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(100, 116, 139)
    pdf.cell(0, 5, lat(f"Edite le {auj:%d/%m/%Y}"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_text_color(0, 0, 0)

    pdf.titre_section("Indicateurs du mois")
    pdf.cartes([("CA signe HT", fcfa(k["ca"])), ("Marge prevue", fcfa(k["marge"])), ("Encaisse TTC", fcfa(k["encaisse"])),
                ("Depenses", fcfa(k["dep"])), ("Resultat de tresorerie", fcfa(k["encaisse"] - k["dep"])),
                ("Taux de conversion", f"{k['conversion']:.0f} %" if k["conversion"] is not None else "-"),
                ("Devis emis", str(len(k["emis"]))), ("Contrats signes", str(len(k["signes"]))), ("Devis refuses", str(len(k["refuses"])))])

    mois = pd.period_range(end=periode, periods=12, freq="M")
    sig = serie_mensuelle(data["devis"][data["devis"]["statut"] == "Validé"], "date_decision", mois, "prix_ttc")
    enc = serie_mensuelle(data["paiements"], "date_paiement", mois, "montant")
    dep = serie_mensuelle(depenses_caisse(data), "date", mois, "montant")
    pdf.titre_section("12 mois en un coup d'oeil (en millions de FCFA)")
    pdf.barres([m.strftime("%m/%y") for m in mois], {"Signe TTC": list(sig / 1e6), "Encaisse": list(enc / 1e6), "Depenses": list(dep / 1e6)},
               [(37, 99, 235), (34, 197, 94), (245, 158, 11)])

    noms = data["clients"].set_index("id")["nom"]
    pdf.titre_section("Contrats signes ce mois")
    s = k["signes"].sort_values("date_decision")
    pdf.table(["Devis", "Client", "Objet", "Montant TTC"], [[r["id"], noms.get(r["client_id"], "?"), r["objet"], fcfa(r["prix_ttc"])] for _, r in s.iterrows()][:20],
              [22, 55, 70, 43], "LLLR")

    situ = situation_paiements(data)
    imp = situ[situ["echu_impaye"] > 0].sort_values("echu_impaye", ascending=False)
    pdf.titre_section(f"Impayes a ce jour ({len(imp)} contrat(s), {fcfa(imp['echu_impaye'].sum())})")
    pdf.table(["Client", "Contrat", "Impaye", "Jours"], [[r["client"], r["objet"], fcfa(r["echu_impaye"]), int(r["jours_retard"])] for _, r in imp.head(12).iterrows()],
              [55, 70, 45, 20], "LLRR")

    ch = suivi_chantiers(data)
    att = ch[ch["etat"].isin(["En retard", "À risque"])].sort_values("jours_retard", ascending=False)
    pdf.titre_section(f"Projets en retard ou a risque ({len(att)})")
    pdf.table(["Projet", "Responsable", "Avancement", "Retard (j)", "Etat"],
              [[r["nom"], r["responsable"], f"{r['avancement']:.0f} %", int(r["jours_retard"]), r["etat"]] for _, r in att.head(12).iterrows()],
              [65, 35, 28, 26, 36], "LLRRL")

    rel = data["devis"][(data["devis"]["statut"] == "En attente") & (data["devis"]["date_devis"] <= auj - timedelta(days=int(PARAM["relance_jours"])))]
    pdf.titre_section(f"Devis a relancer ({len(rel)})")
    pdf.table(["Devis", "Client", "Date", "Montant TTC"],
              [[r["id"], noms.get(r["client_id"], "?"), f"{r['date_devis']:%d/%m/%Y}", fcfa(r["prix_ttc"])] for _, r in rel.sort_values("prix_ttc", ascending=False).head(12).iterrows()],
              [22, 70, 28, 70], "LLLR")
    return bytes(pdf.output())


def releve_creances_pdf(data: dict) -> bytes:
    cr = creances_agees(data)
    pdf = RapportPDF("Releve des creances")
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 9, lat("Releve des creances clients"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 5, lat(f"Situation au {date.today():%d/%m/%Y}"), new_x="LMARGIN", new_y="NEXT")
    if cr.empty:
        pdf.ln(6)
        pdf.cell(0, 7, "Aucune creance en retard.")
        return bytes(pdf.output())
    par = cr.groupby("tranche")["restant"].sum().reindex(TRANCHES_AGE, fill_value=0)
    pdf.titre_section("Anciennete des creances")
    pdf.cartes([("Total en retard", fcfa(cr["restant"].sum()))] + [(t, fcfa(v)) for t, v in par.items()], 3)
    pdf.titre_section("Detail par client")
    pdf.table(["Client", "Telephone", "Echeance", "Prevue le", "Reste du", "Jours"],
              [[r["client"], r["telephone"], r["libelle"], f"{r['date_echeance']:%d/%m/%Y}", fcfa(r["restant"]), int(r["jours"])] for _, r in cr.sort_values("jours", ascending=False).iterrows()],
              [45, 30, 38, 22, 38, 17], "LLLLRR")
    return bytes(pdf.output())


def rapport_excel(data: dict, periode: pd.Period) -> bytes:
    k = indicateurs_mois(data, periode)
    noms = data["clients"].set_index("id")["nom"]
    synthese = pd.DataFrame([
        ("Période", nom_mois(periode)), ("CA signé HT", k["ca"]), ("Marge prévue", k["marge"]), ("Encaissé TTC", k["encaisse"]),
        ("Dépenses", k["dep"]), ("Résultat de trésorerie", k["encaisse"] - k["dep"]),
        ("Taux de conversion (%)", round(k["conversion"], 1) if k["conversion"] is not None else ""),
        ("Devis émis", len(k["emis"])), ("Contrats signés", len(k["signes"])), ("Devis refusés", len(k["refuses"]))], columns=["Indicateur", "Valeur"])
    ch = suivi_chantiers(data)
    situ = situation_paiements(data)
    sfp = situation_factures(data)
    sfp = sfp[sfp["date_emission"].between(periode.start_time, periode.end_time)]
    m = f"({DEVISE})"
    feuilles = {  # nom : (tableau, noms de colonnes, colonnes à totaliser)
        "Synthèse": (synthese, {}, ()),
        "Devis émis": (k["emis"].assign(client=k["emis"]["client_id"].map(noms))[["id", "date_devis", "client", "objet", "prix_ht", "prix_ttc", "statut"]],
                       {"id": "N°", "date_devis": "Date", "client": "Client", "objet": "Objet", "prix_ht": f"Prix HT {m}", "prix_ttc": f"Prix TTC {m}", "statut": "Statut"},
                       (f"Prix HT {m}", f"Prix TTC {m}")),
        "Contrats signés": (k["signes"].assign(client=k["signes"]["client_id"].map(noms))[["id", "date_decision", "client", "objet", "prix_ht", "cout_revient", "prix_ttc"]],
                            {"id": "N°", "date_decision": "Signé le", "client": "Client", "objet": "Objet", "prix_ht": f"Prix HT {m}",
                             "cout_revient": f"Coût de revient {m}", "prix_ttc": f"Prix TTC {m}"},
                            (f"Prix HT {m}", f"Coût de revient {m}", f"Prix TTC {m}")),
        "Paiements": (k["paiements"][["id", "devis_id", "date_paiement", "montant", "mode", "reference"]],
                      {"id": "N°", "devis_id": "Devis", "date_paiement": "Date", "montant": f"Montant {m}", "mode": "Mode", "reference": "Référence"}, (f"Montant {m}",)),
        "Dépenses": (k["depenses"][["id", "date", "chantier_id", "categorie", "fournisseur", "description", "montant"]],
                     {"id": "N°", "date": "Date", "chantier_id": "Projet", "categorie": "Catégorie", "fournisseur": "Fournisseur",
                      "description": "Description", "montant": f"Montant {m}"}, (f"Montant {m}",)),
        "Projets": (ch[["id", "nom", "responsable", "date_debut", "date_fin_prevue", "avancement", "theorique", "jours_retard", "etat", "depenses"]],
                      {"id": "N°", "nom": "Projet", "responsable": "Responsable", "date_debut": "Début", "date_fin_prevue": "Fin prévue",
                       "avancement": "Avancement réel (%)", "theorique": "Avancement attendu (%)", "jours_retard": "Jours de retard",
                       "etat": "État", "depenses": f"Dépenses {m}"}, (f"Dépenses {m}",)),
        "Factures": (sfp[["numero", "date_emission", "client", "type", "montant_ht", "montant_ttc", "paye", "reste", "date_echeance", "statut_paiement"]],
                     {"numero": "N°", "date_emission": "Émise le", "client": "Client", "type": "Nature", "montant_ht": f"HT {m}", "montant_ttc": f"TTC {m}",
                      "paye": f"Réglé {m}", "reste": f"Reste dû {m}", "date_echeance": "Échéance", "statut_paiement": "Statut"},
                     (f"HT {m}", f"TTC {m}", f"Réglé {m}", f"Reste dû {m}")),
        "Créances": (situ.sort_values("echu_impaye", ascending=False),
                     {"devis_id": "Devis", "client": "Client", "telephone": "Téléphone", "objet": "Contrat", "montant_ttc": f"Montant TTC {m}",
                      "encaisse": f"Encaissé {m}", "reste": f"Reste {m}", "echu_impaye": f"Échu impayé {m}", "jours_retard": "Jours de retard"},
                     (f"Montant TTC {m}", f"Encaissé {m}", f"Reste {m}", f"Échu impayé {m}")),
    }
    tampon = io.BytesIO()
    with pd.ExcelWriter(tampon, engine="openpyxl", datetime_format="DD/MM/YYYY", date_format="DD/MM/YYYY") as w:
        for nom, (df, renommer, sommes) in feuilles.items():
            feuille_pro(w, nom, df.rename(columns=renommer), f"{CABINET['nom']} - {nom} - {nom_mois(periode)}", sommes)
        feuilles_fournisseurs(w, data)
    return tampon.getvalue()


def page_reporting() -> None:
    data = charger()
    entete_page("Reporting", "Rapports prêts à imprimer ou à envoyer", data)
    auj = pd.Timestamp(date.today())
    dv = data["devis"]
    if dv.empty:
        st.info("Les rapports sont disponibles dès les premiers devis.")
        return
    premier = min(dv["date_devis"].min(), auj).to_period("M")
    liste = list(pd.period_range(premier, auj.to_period("M"), freq="M"))[::-1]
    periode = st.selectbox("Mois du rapport", liste, format_func=nom_mois, key=f"rep_mois_{est_demo()}")
    k = indicateurs_mois(data, periode)
    a, b, c, d = st.columns(4)
    a.metric("CA signé HT", court(k["ca"]), border=True)
    b.metric("Encaissé TTC", court(k["encaisse"]), border=True)
    c.metric("Dépenses", court(k["dep"]), border=True)
    d.metric("Devis émis", len(k["emis"]), border=True)
    st.markdown("---")
    x, y, z = st.columns(3)
    nom_fichier = f"{periode.year}-{periode.month:02d}"
    with x.container(border=True):
        st.markdown("**Rapport mensuel (PDF)**")
        st.caption("Indicateurs, graphique 12 mois, contrats signés, impayés, projets à surveiller, devis à relancer.")
        st.download_button("Télécharger le PDF", rapport_mensuel_pdf(data, periode), f"rapport_{nom_fichier}.pdf", "application/pdf", key="dl_rapport_pdf")
    with y.container(border=True):
        st.markdown("**Rapport détaillé (Excel)**")
        st.caption("9 feuilles : synthèse, devis, contrats, paiements, dépenses, projets, créances, fiche fournisseurs et matériaux.")
        st.download_button("Télécharger l'Excel", rapport_excel(data, periode), f"rapport_{nom_fichier}.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_rapport_xls")
    with z.container(border=True):
        st.markdown("**Relevé des créances (PDF)**")
        st.caption("Impayés classés par ancienneté, avec téléphone du client. Prêt pour le recouvrement.")
        st.download_button("Télécharger le relevé", releve_creances_pdf(data), f"creances_{date.today():%Y%m%d}.pdf", "application/pdf", key="dl_creances")
    with st.container(border=True):
        st.markdown("**Dossier fournisseurs (Word)**")
        st.caption("Synthèse, liste, puis une fiche par fournisseur avec ses coordonnées, son solde et ses matériaux.")
        st.download_button("Télécharger le dossier Word", fournisseurs_docx(data), f"fournisseurs_{date.today():%Y%m%d}.docx",
                           "application/vnd.openxmlformats-officedocument.wordprocessingml.document", key="dl_rapport_docx")
    st.caption("Les devis individuels se téléchargent en PDF depuis « Devis et contrats » > « Décision et PDF ».")


# =============================================================================
# 12 quater. PAGE : ADMINISTRATION
# =============================================================================
def lister_sauvegardes() -> list[Path]:
    return sorted(DOSSIER_SAUVEGARDES.glob("*.xlsx"), reverse=True) if DOSSIER_SAUVEGARDES.exists() else []


def creer_sauvegarde(data: dict, etiquette: str = "manuelle") -> Path:
    exiger("systeme.sauvegarder")
    DOSSIER_SAUVEGARDES.mkdir(exist_ok=True)
    chemin = DOSSIER_SAUVEGARDES / f"donnees_{datetime.now():%Y%m%d_%H%M%S}_{etiquette}.xlsx"
    chemin.write_bytes(export_excel(data))
    return chemin


def restaurer(contenu: bytes) -> list[str]:
    exiger("systeme.restaurer")
    feuilles = pd.read_excel(io.BytesIO(contenu), sheet_name=None, dtype=str)
    tables = [t for t in SCHEMA if t in feuilles and t not in TABLES_SENSIBLES and t != "journal"]
    if "clients" not in tables or "devis" not in tables:
        raise ValueError("Ce fichier ne ressemble pas à une sauvegarde PILOT-CABINET.")
    nouvelles = {t: normaliser(t, feuilles[t]) for t in tables}

    def appliquer(d):
        for t, df in nouvelles.items():
            d[t] = df
        return list(nouvelles)
    modifier(appliquer, action="Restauration d'une sauvegarde")
    return tables


def page_administration() -> None:
    data = charger()
    entete_page("Administration", "Utilisateurs, droits, sauvegardes et journal d'activité", data)
    moi = utilisateur_courant()
    if moi["role"] != "Administrateur":
        st.error("Cette page est réservée aux administrateurs.")
        return
    t1, t2, t3, t4, t5, t6, t7 = st.tabs(["Utilisateurs", "Rôles et droits", "Sauvegardes", "Journal d'activité", "Système", "Sécurité", "Données personnelles"])
    us = data["utilisateurs"]

    with t1:
        if est_demo():
            st.info("Mode démonstration : ces comptes sont fictifs et ne servent pas à se connecter.")
        tableau(us, id="N°", nom="Nom", identifiant="Identifiant", role="Rôle", actif="Actif")
        with st.form(cle("form_user")):
            st.markdown("**Nouvel utilisateur**")
            a, b = st.columns(2)
            nom = a.text_input("Nom complet")
            ident = b.text_input("Identifiant de connexion")
            role = a.selectbox("Rôle", ROLES_PERSONNEL + [ROLE_EXTERNE], index=1)
            externes = data["equipe"][data["equipe"]["type"] == "Externe"].set_index("id")
            membre_lie = b.selectbox("Intervenant externe lié (rôle « Intervenant externe » uniquement)", [""] + list(externes.index), key=cle("n_membre"),
                                     format_func=lambda i: "-" if not i else f"{externes.at[i, 'nom']} ({externes.at[i, 'organisation']})")
            mdp = b.text_input("Mot de passe (8 caractères minimum)", type="password")
            mdp2 = a.text_input("Confirmer le mot de passe", type="password")
            mail_u = b.text_input("Adresse e-mail (facultative, sert à la réinitialisation)")
            if st.form_submit_button("Créer l'utilisateur", type="primary"):
                nom_p, e_nom = verifier_nom(nom, "Particulier", "Le nom")
                ident_n, e_id = verifier_identifiant(ident)
                mail_n, e_mail_u = verifier_email(mail_u, obligatoire=False)
                erreur = verifier_mot_de_passe_fort(mdp, mdp2, ident_n, nom_p)
                if e_nom or e_id or e_mail_u:
                    st.error(e_nom or e_id or e_mail_u)
                elif ident_n in set(us["identifiant"]):
                    st.error("Cet identifiant existe déjà.")
                elif erreur:
                    st.error(erreur)
                elif role == ROLE_EXTERNE and not membre_lie:
                    st.error("Choisissez l'intervenant externe auquel ce compte est lié (créez-le d'abord dans Équipe).")
                else:
                    modifier(lambda d: ajouter(d, "utilisateurs", "US", {"nom": nom_p, "identifiant": ident_n, "role": role,
                                                                         "membre_id": membre_lie if role == ROLE_EXTERNE else "",
                                                                         "mot_de_passe": hacher(mdp), "actif": "oui", "email": mail_n, "email_verifie": "oui",
                                                                         "consentement_le": maintenant_iso()}) and ["utilisateurs"],
                             action=f"Création de l'utilisateur {ident_n} ({role})", permission="utilisateurs.gerer")
                    flash("Utilisateur créé.")
        if not us.empty:
            with st.expander("Modifier un utilisateur"):
                m = us.set_index("id")
                uid = st.selectbox("Utilisateur", list(m.index), format_func=lambda i: f"{m.at[i, 'nom']} ({m.at[i, 'identifiant']})", key="edit_user")
                ligne = m.loc[uid]
                a, b = st.columns(2)
                nouveau_role = a.selectbox("Rôle", list(ROLES), index=list(ROLES).index(ligne["role"]) if ligne["role"] in ROLES else 1, key=cle("e_role"))
                actif = b.toggle("Compte actif", value=ligne["actif"] == "oui", key=cle("e_actif"))
                ext_e = data["equipe"][data["equipe"]["type"] == "Externe"].set_index("id")
                opts_m = [""] + list(ext_e.index)
                membre_e = a.selectbox("Intervenant externe lié", opts_m, index=opts_m.index(ligne["membre_id"]) if ligne["membre_id"] in opts_m else 0,
                                       key=cle("e_membre"), format_func=lambda i: "-" if not i else f"{ext_e.at[i, 'nom']} ({ext_e.at[i, 'organisation']})")
                nouveau_mail = b.text_input("Adresse e-mail", ligne["email"], key=cle("e_mail"))
                nouveau_mdp = a.text_input("Nouveau mot de passe (laisser vide pour ne pas changer)", type="password", key=cle("e_mdp"))
                if st.button("Enregistrer les modifications", key=cle("e_save")):
                    autres_admins = us[(us["role"] == "Administrateur") & (us["actif"] == "oui") & (us["id"] != uid)]
                    if (nouveau_role != "Administrateur" or not actif) and ligne["role"] == "Administrateur" and autres_admins.empty:
                        st.error("Il doit rester au moins un administrateur actif.")
                    elif not est_demo() and ligne["identifiant"] == moi["identifiant"] and not actif:
                        st.error("Vous ne pouvez pas désactiver votre propre compte.")
                    elif nouveau_role == ROLE_EXTERNE and not membre_e:
                        st.error("Un compte « Intervenant externe » doit être lié à un intervenant de l'équipe.")
                    elif nouveau_mdp and (e_mdp := verifier_mot_de_passe_fort(nouveau_mdp, nouveau_mdp, ligne["identifiant"], ligne["nom"])):
                        st.error(e_mdp)
                    elif (mail_v := verifier_email(nouveau_mail, obligatoire=False))[1]:
                        st.error(mail_v[1])
                    else:
                        valeurs = {"role": nouveau_role, "actif": "oui" if actif else "non", "email": mail_v[0],
                                   "membre_id": membre_e if nouveau_role == ROLE_EXTERNE else ""}
                        if nouveau_role != ligne["role"] or valeurs["membre_id"] != ligne["membre_id"]:
                            valeurs["session_v"] = float(ligne["session_v"]) + 1  # les droits ont changé : sessions refermées
                        if nouveau_mdp or not actif:  # mot de passe changé ou compte désactivé : toutes ses sessions sont fermées
                            valeurs["session_v"] = float(ligne["session_v"]) + 1
                        if nouveau_mdp:
                            valeurs["mot_de_passe"] = hacher(nouveau_mdp)
                        modifier(lambda d: (maj(d, "utilisateurs", uid, valeurs), ["utilisateurs"])[1],
                                 action=f"Modification de l'utilisateur {ligne['identifiant']}", permission="utilisateurs.gerer")
                        if not est_demo() and ligne["identifiant"] == moi["identifiant"] and "session_v" in valeurs:
                            st.session_state.user["session_v"] = int(valeurs["session_v"])
                        flash("Utilisateur mis à jour.")

    with t2:
        noms_pages = {"accueil": "Tableau de bord", "clients": "Clients", "devis": "Devis et contrats", "chantiers": "Projets",
                      "paiements": "Paiements", "taches": "Tâches", "calendrier": "Calendrier", "documents": "Documents",
                      "fournisseurs": "Fournisseurs", "equipe": "Équipe", "finance": "États financiers", "budget": "Budget",
                      "marketing": "Marketing", "prevision": "Prévisions", "reporting": "Rapports", "parametres": "Paramètres",
                      "admin": "Administration", "espace_client": "Espace client", "fiche_chantier": "Fiche projet", "factures": "Facturation", "achats": "Achats", "portail": "Portail client"}
        matrice = pd.DataFrame({r: ["✔" if p in v["pages"] else "" for p in noms_pages] for r, v in ROLES.items()}, index=list(noms_pages.values()))
        matrice.loc["Modification des données"] = ["Tout" if v["ecriture"] is None else ("Non" if not v["ecriture"] else "Partielle") for v in ROLES.values()]
        st.dataframe(matrice, **PLEINE_LARGEUR)
        for r, v in ROLES.items():
            st.markdown(f"- **{r}** : {v['detail']}")

    with t3:
        if est_demo():
            st.info("Mode démonstration : aucune sauvegarde n'est écrite sur le disque. Passez en mode réel pour sauvegarder vos données.")
        else:
            st.caption("Une sauvegarde automatique est faite chaque jour au premier enregistrement (mode Excel). Vous pouvez en créer une à tout moment.")
            if st.button("Créer une sauvegarde maintenant", type="primary"):
                chemin = creer_sauvegarde(data)
                modifier(lambda d: ajouter(d, "journal", "JN", {"date_heure": f"{datetime.now():%Y-%m-%d %H:%M:%S}", "utilisateur": moi["nom"],
                                                                "action": f"Sauvegarde manuelle {chemin.name}"}) and ["journal"], ignorer_droits=True, permission="systeme.sauvegarder")
                flash(f"Sauvegarde créée : {chemin.name}")
            fichiers = lister_sauvegardes()
            st.markdown(f"**{len(fichiers)} sauvegarde(s)** dans `{DOSSIER_SAUVEGARDES}`")
            for f in fichiers[:8]:
                a, b = st.columns([4, 1])
                a.write(f"{f.name}  ·  {f.stat().st_size / 1024:.0f} Ko")
                b.download_button("Télécharger", f.read_bytes(), f.name, key=f"dl_{f.name}")
            st.markdown("**Restaurer une sauvegarde**")
            st.warning("La restauration remplace clients, devis, projets, paiements et dépenses actuels. Une copie de sécurité du jour est conservée. Les comptes utilisateurs ne changent pas.")
            source = st.selectbox("Sauvegarde", [""] + [f.name for f in fichiers], key=cle("rest_src"))
            envoi = st.file_uploader("... ou un fichier .xlsx", ["xlsx"], key=cle("rest_up"))
            if st.checkbox("Je confirme vouloir remplacer les données actuelles", key=cle("rest_ok")) and st.button("Restaurer", key=cle("rest_btn")):
                try:
                    if envoi is not None:
                        restaurer(envoi.getvalue())
                    elif source:
                        restaurer((DOSSIER_SAUVEGARDES / Path(source).name).read_bytes())
                    else:
                        st.error("Choisissez une sauvegarde ou un fichier.")
                        st.stop()
                    flash("Données restaurées.")
                except ValueError as e:
                    st.error(str(e))
                except Exception as e:
                    st.error(f"Restauration impossible : {e}")

    with t4:
        j = data["journal"].sort_values("date_heure", ascending=False)
        qui = st.multiselect("Utilisateur", sorted(j["utilisateur"].unique()))
        if qui:
            j = j[j["utilisateur"].isin(qui)]
        tableau(j.head(300), date_heure="Date et heure", utilisateur="Utilisateur", action="Action")
        st.caption("Le journal garde les 3 000 dernières actions.")

    with t5:
        lignes = pd.DataFrame({"Table": list(SCHEMA), "Lignes": [len(data[t]) for t in SCHEMA]})
        a, b = st.columns(2)
        a.markdown(f"**Stockage** : {'Google Sheets' if mode_sheets() else 'Fichier Excel ' + FICHIER_DONNEES.name}  \n"
                   f"**Streamlit** : {st.__version__}  \n**Cabinet** : {CABINET['nom']}  \n**TVA par défaut** : {TVA_DEFAUT:g} %")
        a.caption("Le nom du cabinet, la TVA, l'IFU et les listes de choix se modifient en haut de app.py.")
        b.dataframe(lignes, hide_index=True, **PLEINE_LARGEUR)

    with t6:
        onglet_securite(data, moi)
    with t7:
        onglet_donnees_personnelles(data)


def onglet_securite(data: dict, moi: dict) -> None:
    cfg = config_securite()
    us, cx = data["utilisateurs"], data["connexions"]
    st.markdown("**État de la protection**")
    etat = pd.DataFrame([
        ("Envoi d'e-mails (vérification, réinitialisation)", "Configuré" if config_smtp() else "NON configuré : section [smtp] absente des secrets"),
        ("Chiffrement des secrets MFA", "Actif" if lire_secret("cle_chiffrement") else "ABSENT : ajoutez cle_chiffrement aux secrets"),
        ("Double authentification obligatoire pour", ", ".join(cfg["mfa_roles"]) or "aucun rôle"),
        ("Expiration des sessions", f"{cfg['inactivite_min']} min d'inactivité, {cfg['duree_max_h']} h au maximum"),
        ("Verrouillage des connexions", f"{MAX_ECHECS} échecs : 15 min ; {MAX_ECHECS_JOUR} échecs en 24 h : 1 h (conservé même après redémarrage)"),
        ("Vérification d'e-mail à l'inscription", "Oui" if cfg["verification_email"] else "NON (désactivée dans les secrets)"),
    ], columns=["Protection", "État"])
    st.dataframe(etat, hide_index=True, **PLEINE_LARGEUR)
    if not est_demo():
        st.markdown("**Comptes**")
        vue = us.assign(mfa=np.where(us["mfa_actif"] == "oui", "Activée", "Non"),
                        verifie=np.where(us["email_verifie"] == "non", "En attente", "Oui"))
        tableau(vue, identifiant="Identifiant", role="Rôle", actif="Actif", verifie="E-mail vérifié", mfa="MFA")
        sans_mfa = us[(us["role"].isin(cfg["mfa_roles"])) & (us["mfa_actif"] != "oui")]
        if len(sans_mfa):
            st.warning("Comptes devant activer la double authentification à leur prochaine connexion : " + ", ".join(sans_mfa["identifiant"]))
        verrouilles = [i for i in sorted(set(cx["identifiant"])) if secondes_verrou(data, i) > 0]
        st.markdown("**Verrouillages en cours** : " + (", ".join(verrouilles) if verrouilles else "aucun"))
        if len(us):
            m = us.set_index("id")
            uid = st.selectbox("Compte à gérer", list(m.index), format_func=lambda i: f"{m.at[i, 'nom']} ({m.at[i, 'identifiant']})", key="secu_compte")
            ident = m.at[uid, "identifiant"]
            a, b, c = st.columns(3)
            if a.button("Fermer ses sessions", key=cle("secu_deco"), **PLEINE_LARGEUR):
                modifier(lambda d: (reviser_session(d, uid), ["utilisateurs"])[1], action=f"Sessions fermées de force : {ident}", permission="securite.administrer")
                if ident == moi["identifiant"]:
                    fermer_session("Vos sessions ont été fermées.")
                flash("Sessions fermées.")
            if b.button("Réinitialiser sa MFA", key=cle("secu_mfa"), **PLEINE_LARGEUR):
                def raz(d):
                    maj(d, "utilisateurs", uid, {"mfa_actif": "", "mfa_secret": "", "mfa_codes": "", "mfa_pas": 0})
                    reviser_session(d, uid)
                    return ["utilisateurs"]
                modifier(raz, action=f"MFA réinitialisée : {ident}", permission="securite.administrer")
                if ident == moi["identifiant"]:
                    fermer_session("Votre MFA a été réinitialisée. Reconnectez-vous pour la reconfigurer.")
                flash("MFA réinitialisée : l'utilisateur la reconfigurera à sa prochaine connexion.")
            if c.button("Déverrouiller", key=cle("secu_deverr"), **PLEINE_LARGEUR):
                modifier(lambda d: (noter(d, ident, True, "déverrouillage par un administrateur"), ["connexions"])[1],
                         action=f"Compte déverrouillé : {ident}", permission="securite.administrer")
                flash("Compte déverrouillé.")
        st.markdown("**Dernières tentatives de connexion**")
        tableau(cx.sort_values("date_heure", ascending=False).head(100), date_heure="Date et heure", identifiant="Identifiant",
                succes="Réussie", evenement="Événement")
    else:
        st.info("Mode démonstration : les connexions, verrouillages et sessions n'existent qu'avec vos vraies données.")


def onglet_donnees_personnelles(data: dict) -> None:
    st.caption("Les données personnelles ne sont conservées que le temps nécessaire. Les pièces comptables (devis, factures, paiements) sont gardées "
               "selon les obligations légales ; seule l'identité est effacée.")
    with st.form(cle("form_retention")):
        st.markdown("**Durées de conservation**")
        a, b, c = st.columns(3)
        r1 = a.number_input("Prospects sans suite (mois)", 6, 120, param_retention(data, "ret_prospects_mois"))
        r2 = b.number_input("Journal d'activité (mois)", 6, 120, param_retention(data, "ret_journal_mois"))
        r3 = c.number_input("Journal de connexion (jours)", 30, 730, param_retention(data, "ret_connexions_jours"))
        if st.form_submit_button("Enregistrer", type="primary"):
            modifier(lambda d: enregistrer_parametres(d, {"ret_prospects_mois": str(int(r1)), "ret_journal_mois": str(int(r2)),
                                                          "ret_connexions_jours": str(int(r3))}),
                     action="Durées de conservation modifiées", permission="donnees.purger")
            flash("Durées enregistrées.")
    st.markdown("**Fiches prospects inactives**")
    cand = prospects_inactifs(data, param_retention(data, "ret_prospects_mois"))
    if cand.empty:
        st.success("Aucune fiche à anonymiser.")
    else:
        tableau(cand, id="N°", nom="Nom", derniere_activite="Dernière activité")
        if st.checkbox(f"Je confirme l'anonymisation de ces {len(cand)} fiche(s) (irréversible)", key=cle("purge_ok")) and st.button("Anonymiser ces fiches", key=cle("purge_btn")):
            ids = list(cand["id"])

            def tout(d):
                for i in ids:
                    anonymiser_client(d, i)
                return ["clients", "utilisateurs", "jetons", "connexions", "demandes_info", "interactions", "decisions_devis"]
            modifier(tout, action=f"Anonymisation de {len(ids)} prospect(s) inactif(s)", permission="donnees.anonymiser")
            flash("Fiches anonymisées.")
    st.markdown("**Traces techniques**")
    if st.button("Purger maintenant les connexions, codes et journaux périmés", key=cle("purge_tech")):
        modifier(lambda d: purger_technique(d, forcer=True), action="Purge des traces techniques", permission="donnees.purger")
        flash("Purge effectuée.")
    st.markdown("**Demande d'un client (accès ou effacement)**")
    cl = data["clients"][data["clients"]["anonymise_le"] == ""]
    if cl.empty:
        st.caption("Aucun client.")
        return
    m = cl.set_index("id")
    cid = st.selectbox("Client", list(m.index), format_func=lambda i: f"{i} | {m.at[i, 'nom']}", key="rgpd_client")
    st.download_button("Télécharger toutes ses données (JSON)", donnees_client_json(data, cid), f"donnees_{cid}.json", key=f"dl_rgpd_{cid}")
    st.warning("L'anonymisation efface nom, contacts, notes, messages et compte de ce client. Elle est définitive.")
    confirmation = st.text_input(f"Tapez {cid} pour confirmer", key=cle("rgpd_conf"))
    if st.button("Anonymiser ce client", key=cle("rgpd_btn"), disabled=confirmation.strip() != cid):
        modifier(lambda d: anonymiser_client(d, cid), action=f"Anonymisation du client {cid}", permission="donnees.anonymiser")
        flash("Client anonymisé.")


# =============================================================================
# 12 quinquies. TÂCHES, BUDGET, FOURNISSEURS, ÉQUIPE, CALENDRIER, DOCUMENTS, PARAMÈTRES
# =============================================================================
def appliquer_parametres(data: dict) -> None:
    """Applique les réglages enregistrés (identité du cabinet, valeurs par défaut)."""
    for _, p in data["parametres"].iterrows():
        cle_, val = p["id"], p["valeur"]
        if cle_.startswith("cabinet_") and cle_[8:] in CABINET:
            CABINET[cle_[8:]] = val
        elif cle_ in PARAM:
            try:
                PARAM[cle_] = float(val)
            except ValueError:
                pass


def enregistrer_parametres(d: dict, valeurs: dict) -> list[str]:
    for cle_, val in valeurs.items():
        if cle_ in set(d["parametres"]["id"]):
            maj(d, "parametres", cle_, {"valeur": val})
        else:
            ajouter(d, "parametres", "PR", {"id": cle_, "valeur": val})
    return ["parametres"]


def noms_equipe(data: dict, internes_seulement: bool = False) -> list[str]:
    """Membres actifs de l'équipe : seuls noms proposés pour désigner un responsable."""
    eq = data["equipe"]
    eq = eq[eq["actif"] != "non"]
    if internes_seulement:
        eq = eq[eq["type"] != "Externe"]
    return sorted({n for n in eq["nom"] if n})


def tous_responsables(data: dict) -> list[str]:
    """Équipe + noms déjà présents dans les chantiers et tâches (pour les filtres et les contrôles)."""
    noms = set(data["equipe"]["nom"]) | set(data["chantiers"]["responsable"]) | set(data["taches"]["responsable"])
    return sorted(n for n in noms if n)


def choix_responsable(conteneur, libelle: str, data: dict, courant: str = "", key: str | None = None, vide: bool = False,
                      internes_seulement: bool = False) -> str:
    """Liste déroulante des membres de l'équipe : on ne peut pas saisir un responsable inconnu."""
    equipe = noms_equipe(data, internes_seulement)
    if not equipe:
        conteneur.warning("Aucun membre dans l'équipe : ajoutez-en d'abord dans la page Équipe.")
        return courant
    options = equipe + ([courant] if courant and courant not in equipe else [])
    marque = lambda n: n if n in equipe else f"{n} (hors équipe)"
    if vide and courant == "":
        return conteneur.selectbox(libelle, options, index=None, placeholder="Choisir un membre de l'équipe", key=key, format_func=marque) or ""
    return conteneur.selectbox(libelle, options, index=options.index(courant) if courant in options else 0, key=key, format_func=marque)


# ---------------------------------------------------------------- TÂCHES
def carte_tache(t: pd.Series, noms_ch: pd.Series, auj: pd.Timestamp) -> None:
    retard = t["statut"] != "Terminé" and pd.notna(t["date_echeance"]) and t["date_echeance"] < auj
    couleur_prio = {"Haute": ROUGE, "Normale": JAUNE, "Basse": GRIS}.get(t["priorite"], GRIS)
    echeance = f'<span style="color:{ROUGE if retard else TEXTE2}">⏰ {date_fr(t["date_echeance"])}{" (en retard)" if retard else ""}</span>' if pd.notna(t["date_echeance"]) else ""
    lieu = noms_ch.get(t["chantier_id"], "") if t["chantier_id"] else "Général"
    st.markdown(
        f'<div style="font-weight:700;margin-bottom:4px">{html.escape(t["titre"])}</div>'
        f'<div class="kpi-sous" style="font-size:.78rem">🏗️ {html.escape(str(lieu))[:40]}<br>👤 {html.escape(t["responsable"] or "-")}<br>{echeance}</div>'
        f'<div style="margin-top:6px"><span class="pastille" style="background:{couleur_prio}">{html.escape(t["priorite"])}</span></div>',
        unsafe_allow_html=True)


def page_taches() -> None:
    if est_externe():
        page_taches_externe()
        return
    data = charger()
    entete_page("Tâches", "Planification et suivi du travail de l'équipe", data)
    tk, ch = data["taches"], data["chantiers"]
    auj = pd.Timestamp(date.today())
    noms_ch = ch.set_index("id")["nom"] if not ch.empty else pd.Series(dtype=str)
    en_retard = tk[(tk["statut"] != "Terminé") & tk["date_echeance"].notna() & (tk["date_echeance"] < auj)]
    k = st.columns(4)
    with k[0]:
        carte_kpi("📝", GRIS, "À faire", str((tk["statut"] == "À faire").sum()))
    with k[1]:
        carte_kpi("⚙️", BLEU, "En cours", str((tk["statut"] == "En cours").sum()))
    with k[2]:
        carte_kpi("✅", AQUA, "Terminées", str((tk["statut"] == "Terminé").sum()))
    with k[3]:
        carte_kpi("⏰", ROUGE, "En retard", str(len(en_retard)), '<span class="kpi-sous">échéance dépassée</span>')

    f1, f2, f3 = st.columns(3)
    resp = f1.multiselect("Responsable", tous_responsables(data), key="tk_resp")
    chantier = f2.selectbox("Projet", ["Tous"] + list(noms_ch.index), format_func=lambda i: "Tous les projets" if i == "Tous" else f"{i} | {noms_ch[i]}", key="tk_ch")
    prio = f3.multiselect("Priorité", PRIORITES, key="tk_prio")
    vue = tk
    if resp:
        vue = vue[vue["responsable"].isin(resp)]
    if chantier != "Tous":
        vue = vue[vue["chantier_id"] == chantier]
    if prio:
        vue = vue[vue["priorite"].isin(prio)]

    t1, t2, t3 = st.tabs(["Tableau Kanban", "Liste et modification", "Nouvelle tâche"])
    with t1:
        colonnes = st.columns(3)
        for col, statut in zip(colonnes, STATUTS_TACHE):
            sel = vue[vue["statut"] == statut].sort_values("date_echeance")
            with col:
                st.markdown(f"**{statut}** · {len(sel)}")
                for _, t in sel.head(25).iterrows():
                    with st.container(border=True):
                        carte_tache(t, noms_ch, auj)
                        i = STATUTS_TACHE.index(statut)
                        b1, b2 = st.columns(2)
                        if i > 0 and b1.button("◀", key=f"tk_g_{t['id']}", help=f"Remettre « {STATUTS_TACHE[i - 1]} »"):
                            modifier(lambda d, tid=t["id"], s=STATUTS_TACHE[i - 1]: (maj(d, "taches", tid, {"statut": s}), ["taches"])[1], action=f"Tâche {t['id']} : {STATUTS_TACHE[i - 1]}")
                            st.rerun()
                        if i < 2 and b2.button("▶", key=f"tk_d_{t['id']}", help=f"Passer à « {STATUTS_TACHE[i + 1]} »"):
                            modifier(lambda d, tid=t["id"], s=STATUTS_TACHE[i + 1]: (maj(d, "taches", tid, {"statut": s}), ["taches"])[1], action=f"Tâche {t['id']} : {STATUTS_TACHE[i + 1]}")
                            st.rerun()
                if len(sel) > 25:
                    st.caption(f"+ {len(sel) - 25} autre(s) : voir la liste.")

    with t2:
        tableau(vue.assign(lieu=vue["chantier_id"].map(noms_ch).fillna("Général")).sort_values("date_echeance"), dates=("date_echeance",),
                id="N°", titre="Tâche", lieu="Projet", responsable="Responsable", priorite="Priorité", statut="Statut", date_echeance="Échéance")
        if not vue.empty:
            with st.expander("Modifier ou supprimer une tâche"):
                m = vue.set_index("id")
                tid = st.selectbox("Tâche", list(m.index), format_func=lambda i: f"{i} | {m.at[i, 'titre']}", key="tk_edit")
                ligne = m.loc[tid]
                a, b = st.columns(2)
                e_titre = a.text_input("Titre", ligne["titre"], key=cle(f"tk_t_{tid}"))
                e_resp = choix_responsable(b, "Responsable", data, ligne["responsable"], key=cle(f"tk_r_{tid}"))
                c, d_, e = st.columns(3)
                e_statut = c.selectbox("Statut", STATUTS_TACHE, index=STATUTS_TACHE.index(ligne["statut"]) if ligne["statut"] in STATUTS_TACHE else 0, key=cle(f"tk_s_{tid}"))
                e_prio = d_.selectbox("Priorité", PRIORITES, index=PRIORITES.index(ligne["priorite"]) if ligne["priorite"] in PRIORITES else 1, key=cle(f"tk_p_{tid}"))
                e_ech = e.date_input("Échéance", ligne["date_echeance"].date() if pd.notna(ligne["date_echeance"]) else date.today(), format="DD/MM/YYYY", key=cle(f"tk_e_{tid}"))
                e_desc = st.text_area("Description", ligne["description"], key=cle(f"tk_d_{tid}"))
                x, y = st.columns(2)
                if x.button("Enregistrer", type="primary", key=cle(f"tk_save_{tid}")):
                    if not e_titre.strip():
                        st.error("Le titre est obligatoire.")
                    else:
                        modifier(lambda d: (maj(d, "taches", tid, {"titre": e_titre, "responsable": e_resp, "statut": e_statut, "priorite": e_prio,
                                                                  "date_echeance": e_ech, "description": e_desc}), ["taches"])[1], action=f"Tâche {tid} modifiée")
                        flash("Tâche mise à jour.")
                if y.checkbox("Confirmer la suppression", key=cle(f"tk_c_{tid}")) and y.button("Supprimer", key=cle(f"tk_del_{tid}")):
                    modifier(lambda d: (supprimer(d, "taches", tid), ["taches"])[1], action=f"Tâche {tid} supprimée")
                    flash("Tâche supprimée.")

    with t3:
        with st.form(cle("form_tache")):
            titre = st.text_input("Titre de la tâche *")
            a, b, c = st.columns(3)
            lien = a.selectbox("Projet", [""] + list(noms_ch.index), format_func=lambda i: "Général (hors projet)" if i == "" else f"{i} | {noms_ch[i]}")
            responsable = choix_responsable(b, "Responsable", data)
            priorite = c.selectbox("Priorité", PRIORITES, index=1)
            echeance = a.date_input("Échéance", date.today() + timedelta(days=7), format="DD/MM/YYYY")
            description = st.text_area("Description (facultatif)")
            if st.form_submit_button("Ajouter la tâche", type="primary"):
                if not titre.strip():
                    st.error("Le titre est obligatoire.")
                else:
                    modifier(lambda d: ajouter(d, "taches", "TK", {"chantier_id": lien, "titre": titre, "description": description, "responsable": responsable,
                                                                  "priorite": priorite, "statut": "À faire", "date_creation": date.today(), "date_echeance": echeance}) and ["taches"],
                             action=f"Tâche créée : {titre.strip()}")
                    flash("Tâche ajoutée.")


# ---------------------------------------------------------------- BUDGET
def page_budget() -> None:
    data = charger()
    entete_page("Budget", "Budget prévu, dépenses réelles et marges", data)
    dv = data["devis"]
    signes = dv[dv["statut"] == "Validé"]
    if signes.empty:
        st.info("Le budget apparaît dès qu'un devis est validé.")
        return
    r = rentabilite_chantiers(data)
    r = r.assign(type_projet=r["devis_id"].map(dv.set_index("id")["type_projet"]))
    budget_total, ttc_total = signes["cout_revient"].sum(), signes["prix_ttc"].sum()
    depense = r["depenses"].sum()
    marge = signes["prix_ht"].sum() - budget_total
    t1, t2, t3, t4 = st.tabs(["Vue d'ensemble", "Par type de projet", "Par projet", "Structure des coûts"])

    with t1:
        k = st.columns(4)
        with k[0]:
            carte_kpi("📑", BLEU, "Budget signé (TTC)", court(ttc_total), '<span class="kpi-sous">tous les contrats validés</span>', None, DEVISE)
        with k[1]:
            carte_kpi("🧮", VIOLET, "Coût de revient prévu", court(budget_total), f'<span class="kpi-sous">marge prévue {court(marge)}</span>', None, DEVISE)
        with k[2]:
            carte_kpi("💸", JAUNE, "Dépensé à ce jour", court(depense), f'<span class="kpi-sous">{depense / budget_total * 100:.0f} % du coût prévu</span>' if budget_total else "", None, DEVISE)
        with k[3]:
            carte_kpi("🏦", AQUA, "Reste à dépenser", court(max(budget_total - depense, 0)), '<span class="kpi-sous">sur le budget prévu</span>', None, DEVISE)
        en_cours = r[r["etat"] != "Terminé"].copy()
        en_cours["derive"] = en_cours["conso"] - en_cours["avancement"]
        st.markdown("**Projets à surveiller** (dépenses plus rapides que l'avancement)")
        tableau(en_cours.sort_values("derive", ascending=False).head(8), pourcents=("conso", "avancement"), montants=("budget", "depenses"),
                nom="Projet", responsable="Responsable", budget="Budget prévu", depenses="Dépensé", conso="Budget consommé", avancement="Avancement")

    with t2:
        g = signes.groupby("type_projet").agg(contrats=("id", "count"), cout=("cout_revient", "sum"), ht=("prix_ht", "sum"), ttc=("prix_ttc", "sum")).reset_index()
        g = g.merge(r.groupby("type_projet")["depenses"].sum().rename("depense").reset_index(), on="type_projet", how="left").fillna({"depense": 0})
        g["marge"] = g["ht"] - g["cout"]
        tableau(g.sort_values("ttc", ascending=False), montants=("cout", "ht", "ttc", "depense", "marge"), type_projet="Type de projet", contrats="Contrats",
                cout="Coût de revient", ht="Prix HT", ttc="Budget TTC", depense="Dépensé", marge="Marge prévue")
        fig = go.Figure()
        fig.add_bar(x=g["type_projet"], y=g["cout"], name="Coût de revient prévu", marker_color=BLEU)
        fig.add_bar(x=g["type_projet"], y=g["depense"], name="Dépensé", marker_color=JAUNE)
        fig.update_layout(barmode="group")
        graphique(fig, f"Budget prévu et dépensé par type de projet ({DEVISE})")

    with t3:
        etats = st.multiselect("État", ["Dans les délais", "À risque", "En retard", "À venir", "Terminé"], default=["Dans les délais", "À risque", "En retard", "À venir"], key="bud_etat")
        vue = r[r["etat"].isin(etats)] if etats else r
        tableau(vue.sort_values("ecart"), montants=("budget", "depenses", "ecart"), pourcents=("avancement", "conso"), id="N°", nom="Projet",
                responsable="Responsable", budget="Budget prévu", depenses="Dépensé", conso="Budget consommé", avancement="Avancement", ecart="Écart", etat="État")
        st.caption("Écart = budget prévu à ce stade des travaux moins dépenses réelles. Négatif : on dépense plus que prévu.")
        top = vue.sort_values("budget", ascending=False).head(15)
        if not top.empty:
            fig = go.Figure()
            fig.add_bar(y=top["nom"].str[:30], x=top["budget"], orientation="h", name="Budget prévu", marker_color=BLEU)
            fig.add_bar(y=top["nom"].str[:30], x=top["depenses"], orientation="h", name="Dépensé", marker_color=JAUNE)
            fig.update_yaxes(autorange="reversed")
            fig.update_layout(barmode="group")
            graphique(fig, "15 plus gros projets : budget et dépenses", 120 + 34 * len(top))

    with t4:
        postes = {"Matériaux": signes["materiaux"].sum(), "Main-d'œuvre": signes["main_oeuvre"].sum(),
                  "Équipement": signes["equipement"].sum(), "Sous-traitance": signes["sous_traitance"].sum()}
        postes["Frais généraux"] = max(budget_total - sum(postes.values()), 0)
        g1, g2 = st.columns(2)
        with g1.container(border=True):
            fig = go.Figure(go.Pie(labels=list(postes), values=list(postes.values()), hole=.62, sort=False, textinfo="percent",
                                   marker=dict(colors=PALETTE, line=dict(color=CARTE, width=2))))
            fig.add_annotation(text=f"<b>{court(budget_total)}</b>", showarrow=False, font=dict(size=18))
            graphique(fig, "Structure du coût de revient prévu", 360, margin=dict(l=10, r=10, t=60, b=90),
                      legend=dict(orientation="h", y=-0.02, yanchor="top", x=0.5, xanchor="center", font=dict(size=10)))
        with g2.container(border=True):
            ch = data["chantiers"].merge(signes.set_index("id")[["materiaux", "main_oeuvre", "equipement", "sous_traitance"]], left_on="devis_id", right_index=True)
            prevu = {c: float((ch[col] * ch["avancement"] / 100).sum()) for c, col in
                     (("Matériaux", "materiaux"), ("Main-d'œuvre", "main_oeuvre"), ("Équipement", "equipement"), ("Sous-traitance", "sous_traitance"))}
            reel = depenses_detail(data).query("chantier_id != ''").groupby("categorie")["montant"].sum()
            cats = list(prevu)
            fig = go.Figure()
            fig.add_bar(x=cats, y=[prevu[c] for c in cats], name="Prévu à l'avancement réel", marker_color=BLEU)
            fig.add_bar(x=cats, y=[float(reel.get(c, 0)) for c in cats], name="Dépenses réelles", marker_color=JAUNE)
            fig.update_layout(barmode="group")
            graphique(fig, "Prévu et réel par poste", 360)
        st.caption("Le prévu est le budget direct de chaque poste, proportionnel à l'avancement de chaque projet. Hors frais généraux.")


# ---------------------------------------------------------------- FOURNISSEURS
def _calculer_total_materiaux(materiaux_liste: list[dict]) -> float:
    return round(sum(float(m.get("quantite", 0) or 0) * float(m.get("prix_unitaire", 0) or 0) for m in materiaux_liste or []), 2)


def _editeur_materiaux_dataframe(cle_editeur: str, materiaux_initiaux: list[dict]) -> list[dict]:
    """Tableau éditable : ajouter, modifier ou supprimer les matériaux, quantités et prix unitaires."""
    base = [{"Matériau": r.get("materiau", ""), "Unité": r.get("unite", "unité"), "Nombre": float(r.get("quantite", 0) or 0),
             "Prix unitaire (FCFA)": float(r.get("prix_unitaire", 0) or 0)} for r in (materiaux_initiaux or [])]
    if not base:
        base = [{"Matériau": "", "Unité": "unité", "Nombre": 0.0, "Prix unitaire (FCFA)": 0.0}]
    edite = st.data_editor(pd.DataFrame(base), num_rows="dynamic", hide_index=True, key=cle_editeur,
                           column_config={"Matériau": st.column_config.TextColumn("Matériau *", required=True),
                                          "Unité": st.column_config.TextColumn("Unité"),
                                          "Nombre": st.column_config.NumberColumn("Nombre / Quantité", min_value=0.0, step=1.0),
                                          "Prix unitaire (FCFA)": st.column_config.NumberColumn("Prix unitaire (FCFA)", min_value=0.0, step=500.0)},
                           **PLEINE_LARGEUR)
    sortie = []
    for _, row in edite.iterrows():
        nom = str(row.get("Matériau", "") or "").strip()
        if nom:
            qte = max(0.0, float(row.get("Nombre", 0) or 0))
            prix = max(0.0, float(row.get("Prix unitaire (FCFA)", 0) or 0))
            sortie.append({"materiau": nom, "unite": str(row.get("Unité", "unité") or "unité").strip() or "unité",
                           "quantite": qte, "prix_unitaire": prix, "total": round(qte * prix, 2)})
    return sortie


def lignes_materiaux(data: dict, fid: str) -> list[dict]:
    m = data["materiaux"][data["materiaux"]["fournisseur_id"] == fid]
    return [{"materiau": r["materiau"], "unite": r["unite"], "quantite": r["quantite"], "prix_unitaire": r["prix_unitaire"],
             "total": r["quantite"] * r["prix_unitaire"]} for _, r in m.iterrows()]


def remplacer_materiaux(d: dict, fid: str, mats: list[dict]) -> None:
    d["materiaux"] = d["materiaux"][d["materiaux"]["fournisseur_id"] != fid].reset_index(drop=True)
    for m in mats:
        ajouter(d, "materiaux", "MT", {"fournisseur_id": fid, "materiau": m["materiau"], "unite": m["unite"],
                                       "quantite": m["quantite"], "prix_unitaire": m["prix_unitaire"]})


def page_fournisseurs() -> None:
    data = charger()
    entete_page("Fournisseurs et matériaux", "Catalogue, comparaison des prix et règlements", data)
    fr, mt = data["fournisseurs"], data["materiaux"]
    valeur = float((mt["quantite"] * mt["prix_unitaire"]).sum())
    k = st.columns(4)
    with k[0]:
        carte_kpi("🚚", BLEU, "Fournisseurs actifs", str(int((fr["statut"] == "Actif").sum())), f'<span class="kpi-sous">{len(fr)} au total</span>')
    with k[1]:
        carte_kpi("🧱", VIOLET, "Références matériaux", str(len(mt)))
    with k[2]:
        carte_kpi("📦", AQUA, "Valeur du catalogue", court(valeur), "", None, DEVISE)
    with k[3]:
        carte_kpi("🧾", JAUNE, "Dettes fournisseurs", court(fr["solde"].sum()), f'<span class="kpi-sous">{int((fr["solde"] > 0).sum())} fournisseur(s) à régler</span>', None, DEVISE)

    x1, x2, _ = st.columns([1.3, 1.3, 3])
    x1.download_button("📊 Fournisseurs (Excel)", export_fournisseurs_excel(data), f"fournisseurs_{date.today():%Y%m%d}.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="dl_fr_xls", **PLEINE_LARGEUR)
    x2.download_button("📄 Dossier fournisseurs (Word)", fournisseurs_docx(data), f"fournisseurs_{date.today():%Y%m%d}.docx",
                       "application/vnd.openxmlformats-officedocument.wordprocessingml.document", key="dl_fr_docx", **PLEINE_LARGEUR)
    t_liste, t_comp, t_new, t_edit, t_reg = st.tabs(["Catalogue et fournisseurs", "Comparateur de prix", "Nouveau fournisseur", "Modifier et matériaux", "Règlements"])

    with t_liste:
        q = st.text_input("Rechercher (fournisseur, spécialité, ville, matériau)", key="rech_fourn_q")
        lignes = []
        for _, f in fr.iterrows():
            mats = lignes_materiaux(data, f["id"])
            resume = ", ".join(f"{m['materiau']} (x{m['quantite']:g} à {m['prix_unitaire']:,.0f})".replace(",", " ") for m in mats)
            if q.strip() and q.strip().lower() not in f"{f['nom']} {f['specialite']} {f['ville']} {resume}".lower():
                continue
            lignes.append({"id": f["id"], "nom": f["nom"], "specialite": f["specialite"], "telephone": f["telephone"], "ville": f["ville"],
                           "delai_jours": f["delai_jours"], "statut": f["statut"], "resume": resume or "-",
                           "total": _calculer_total_materiaux(mats), "solde": f["solde"]})
        tableau(pd.DataFrame(lignes, columns=["id", "nom", "specialite", "telephone", "ville", "delai_jours", "statut", "resume", "total", "solde"]),
                montants=("total", "solde"), id="N°", nom="Fournisseur", specialite="Spécialité", telephone="Téléphone", ville="Ville",
                delai_jours="Délai (j)", statut="Statut", resume="Matériaux fournis", total="Total matériaux", solde="Solde dû")
        if not mt.empty:
            st.subheader("Détail des matériaux par fournisseur")
            det = mt.assign(fournisseur=mt["fournisseur_id"].map(fr.set_index("id")["nom"]), total=mt["quantite"] * mt["prix_unitaire"])
            tableau(det.sort_values(["fournisseur", "materiau"]), montants=("prix_unitaire", "total"), fournisseur="Fournisseur", materiau="Matériau",
                    unite="Unité", quantite="Nombre", prix_unitaire="Prix unitaire", total="Total ligne")
        dus = fr[fr["solde"] > 0].sort_values("solde", ascending=False)
        if not dus.empty:
            barres_h(dus["nom"], dus["solde"], [court(v) for v in dus["solde"]], "Soldes dus par fournisseur", JAUNE)

    with t_comp:
        if mt.empty:
            st.info("Ajoutez des matériaux pour comparer les prix.")
        else:
            c = mt.assign(cle=mt["materiau"].str.lower().str.strip(), fournisseur=mt["fournisseur_id"].map(fr.set_index("id")["nom"]))
            lignes = []
            for _, g in c.groupby("cle"):
                moins, plus = g.loc[g["prix_unitaire"].idxmin()], g.loc[g["prix_unitaire"].idxmax()]
                lignes.append({"materiau": moins["materiau"], "nb": g["fournisseur"].nunique(), "min": moins["prix_unitaire"], "chez": moins["fournisseur"],
                               "max": plus["prix_unitaire"], "ecart": (plus["prix_unitaire"] - moins["prix_unitaire"]) / plus["prix_unitaire"] * 100 if plus["prix_unitaire"] else 0})
            comp = pd.DataFrame(lignes).sort_values(["nb", "ecart"], ascending=False)
            tableau(comp, montants=("min", "max"), materiau="Matériau", nb="Fournisseurs", min="Meilleur prix", chez="Chez", max="Prix le plus haut", ecart="Écart (%)")
            st.caption("Un écart n'a de sens que si les unités sont identiques. Vérifiez la colonne « Unité » dans le catalogue.")

    with t_new:
        mats_new = _editeur_materiaux_dataframe(cle("editor_new_fr"), [])
        st.markdown("**Matériaux fournis** : ajoutez autant de lignes que nécessaire.")
        total_new = _calculer_total_materiaux(mats_new)
        st.caption(f"Total calculé des matériaux : **{fcfa(total_new)}**")
        c1, c2, c3 = st.columns(3)
        nom = c1.text_input("Nom du fournisseur *", key=cle("nfr_nom"))
        spec = c2.text_input("Spécialité *", placeholder="Ex. : Ciment, Ferraillage...", key=cle("nfr_spec"))
        tel = c3.text_input("Téléphone", key=cle("nfr_tel"))
        c4, c5, c6, c7 = st.columns(4)
        email = c4.text_input("E-mail", key=cle("nfr_mail"))
        ville = c5.text_input("Ville", "Ouagadougou", key=cle("nfr_ville"))
        delai = c6.number_input("Délai de livraison (jours)", 0, 365, 3, key=cle("nfr_delai"))
        statut = c7.selectbox("Statut", STATUTS_FOURNISSEUR, key=cle("nfr_statut"))
        solde = st.number_input(f"Solde d'ouverture : dettes antérieures ({DEVISE})", min_value=0, value=0, step=10000, key=cle("nfr_solde"),
                                help="Ce que vous deviez déjà à ce fournisseur avant d'utiliser l'outil. Les nouvelles factures et règlements se saisissent dans Achats.")
        notes = st.text_area("Notes et conditions", key=cle("nfr_notes"))
        if st.button("Enregistrer le fournisseur", type="primary", key=cle("nfr_save")):
            if not nom.strip() or not spec.strip():
                st.error("Le nom et la spécialité sont obligatoires.")
            elif nom.strip().lower() in set(fr["nom"].str.lower()):
                st.error("Ce fournisseur existe déjà.")
            elif (cf := controler_contact(tel, email, False))[2]:
                st.error(cf[2])
            elif not re.fullmatch(r"[\w][\w &'’.,()/\-]{1,79}", espaces(nom)):
                st.error("Le nom du fournisseur contient des caractères non autorisés (80 caractères maximum).")
            else:
                tel, email, nom, spec, ville = cf[0], cf[1], espaces(nom), espaces(spec)[:80], espaces(ville)[:60]
                def creer(d):
                    fid = ajouter(d, "fournisseurs", "FR", {"nom": nom, "specialite": spec, "telephone": tel, "email": email, "ville": ville,
                                                           "delai_jours": delai, "statut": statut, "notes": notes, "solde_ouverture": solde})
                    remplacer_materiaux(d, fid, mats_new)
                    return ["fournisseurs", "materiaux"]
                modifier(creer, action=f"Fournisseur créé : {nom.strip()}")
                flash(f"Fournisseur {nom.strip()} enregistré avec {len(mats_new)} matériau(x).")

    with t_edit:
        if fr.empty:
            st.info("Aucun fournisseur.")
        else:
            m = fr.set_index("id")
            fid = st.selectbox("Fournisseur à modifier", list(m.index), format_func=lambda i: f"{i} | {m.at[i, 'nom']} ({m.at[i, 'specialite']})", key="edit_fr_select")
            f = m.loc[fid]
            e1, e2, e3 = st.columns(3)
            e_nom = e1.text_input("Nom *", f["nom"], key=cle(f"efr_nom_{fid}"))
            e_spec = e2.text_input("Spécialité", f["specialite"], key=cle(f"efr_spec_{fid}"))
            e_tel = e3.text_input("Téléphone", f["telephone"], key=cle(f"efr_tel_{fid}"))
            e4, e5, e6, e7 = st.columns(4)
            e_mail = e4.text_input("E-mail", f["email"], key=cle(f"efr_mail_{fid}"))
            e_ville = e5.text_input("Ville", f["ville"], key=cle(f"efr_ville_{fid}"))
            e_delai = e6.number_input("Délai (jours)", 0, 365, int(f["delai_jours"]), key=cle(f"efr_delai_{fid}"))
            e_statut = e7.selectbox("Statut", STATUTS_FOURNISSEUR, index=STATUTS_FOURNISSEUR.index(f["statut"]) if f["statut"] in STATUTS_FOURNISSEUR else 0, key=cle(f"efr_st_{fid}"))
            st.markdown("**Matériaux, quantités et prix unitaires**")
            mats_mod = _editeur_materiaux_dataframe(cle(f"editor_edit_{fid}"), lignes_materiaux(data, fid))
            total_mod = _calculer_total_materiaux(mats_mod)
            st.caption(f"Nouveau total calculé : **{fcfa(total_mod)}**")
            e_solde = st.number_input(f"Solde d'ouverture : dettes antérieures ({DEVISE})", min_value=0, value=int(f["solde_ouverture"]), step=10000, key=cle(f"efr_solde_{fid}"),
                                      help=f"Dette actuelle calculée : {fcfa(f['solde'])} (ouverture + factures - règlements).")
            e_notes = st.text_area("Notes et conditions", f["notes"], key=cle(f"efr_notes_{fid}"))
            b1, b2, b3 = st.columns([2, 2, 1])
            if b1.button("💾 Enregistrer les modifications", type="primary", key=cle(f"efr_save_{fid}"), **PLEINE_LARGEUR):
                cf = controler_contact(e_tel, e_mail, False)
                if not e_nom.strip():
                    st.error("Le nom est obligatoire.")
                elif cf[2]:
                    st.error(cf[2])
                elif not re.fullmatch(r"[\w][\w &'’.,()/\-]{1,79}", espaces(e_nom)):
                    st.error("Le nom du fournisseur contient des caractères non autorisés (80 caractères maximum).")
                else:
                    e_tel, e_mail, e_nom, e_spec, e_ville = cf[0], cf[1], espaces(e_nom), espaces(e_spec)[:80], espaces(e_ville)[:60]

                    def modifier_fr(d, solde_=e_solde):
                        maj(d, "fournisseurs", fid, {"nom": e_nom, "specialite": e_spec or "Général", "telephone": e_tel, "email": e_mail, "ville": e_ville,
                                                    "delai_jours": e_delai, "statut": e_statut, "notes": e_notes, "solde_ouverture": solde_})
                        remplacer_materiaux(d, fid, mats_mod)
                        return ["fournisseurs", "materiaux"]
                    modifier(modifier_fr, action=f"Fournisseur {fid} modifié ({len(mats_mod)} matériau(x))")
                    flash("Fournisseur mis à jour.")
            if b2.button("🔄 Solde d'ouverture = total", key=cle(f"efr_sync_{fid}"), **PLEINE_LARGEUR):
                def aligner(d):
                    maj(d, "fournisseurs", fid, {"solde_ouverture": total_mod})
                    remplacer_materiaux(d, fid, mats_mod)
                    return ["fournisseurs", "materiaux"]
                modifier(aligner, action=f"Solde d'ouverture du fournisseur {fid} aligné")
                flash("Solde d'ouverture aligné sur le total des matériaux.")
            with b3:
                confirme = st.checkbox("Confirmer", key=cle(f"efr_conf_{fid}"))
                if st.button("🗑️ Supprimer", key=cle(f"efr_del_{fid}"), disabled=not confirme, **PLEINE_LARGEUR):
                    def retirer(d):
                        if ((d["commandes"]["fournisseur_id"] == fid).any() or (d["factures_fournisseurs"]["fournisseur_id"] == fid).any()
                                or (d["reglements_fournisseurs"]["fournisseur_id"] == fid).any() or (d["offres_prix"]["fournisseur_id"] == fid).any()
                                or float(d["fournisseurs"].set_index("id").at[fid, "solde"]) > 0.5):
                            return []
                        supprimer(d, "fournisseurs", fid)
                        d["materiaux"] = d["materiaux"][d["materiaux"]["fournisseur_id"] != fid].reset_index(drop=True)
                        return ["fournisseurs", "materiaux"]
                    modifier(retirer, action=f"Fournisseur {fid} supprimé")
                    if fid in set(charger()["fournisseurs"]["id"]):
                        st.error("Suppression impossible : ce fournisseur a des commandes, offres, factures, règlements ou une dette. Passez-le au statut « Suspendu ».")
                    else:
                        flash("Fournisseur supprimé.")

    with t_reg:
        formulaire_reglements(data, "fr")


# ---------------------------------------------------------------- ACHATS
RE_MATERIAU = re.compile(r"[\w][\w &'’.,()/%+\-]{1,79}")
RE_UNITE = re.compile(r"[\w][\w ().²³/\-]{0,29}")


def executer(op, action: str, succes: str, tables, ignorer_droits: bool = False, apres=None, permission: str | None = None) -> bool:
    """Lance une opération qui renvoie un message d'erreur ('' si tout va bien). Succès : enregistre, appelle `apres` puis recharge la page."""
    res: dict = {}

    def f(d):
        err = op(d)
        if err:
            res["err"] = err
            return []
        return list(tables)
    modifier(f, action=action, ignorer_droits=ignorer_droits, permission=permission)
    if res.get("err"):
        st.error(res["err"])
        return False
    if apres:
        apres()
    flash(succes)
    return True


def bon_commande_pdf(c: pd.Series, lignes: pd.DataFrame, fournisseur: pd.Series, chantier: str) -> bytes:
    pdf = FPDF()
    pdf.add_page()

    def ligne(texte, taille=10, style="", h=6, align="L"):
        pdf.set_font("Helvetica", style, taille)
        pdf.multi_cell(0, h, lat(texte), align=align, new_x="LMARGIN", new_y="NEXT")

    ligne(CABINET["nom"], 16, "B", 8)
    ligne(f"{CABINET['adresse']}  |  {CABINET['telephone']}  |  {CABINET['email']}")
    if CABINET["ifu"]:
        ligne(f"IFU : {CABINET['ifu']}")
    pdf.ln(6)
    ligne(f"BON DE COMMANDE N° {c['numero'] or c['id']}", 14, "B", 8, "R")
    ligne(f"Date : {c['date']:%d/%m/%Y}", align="R")
    if pd.notna(c["date_livraison"]):
        ligne(f"Livraison souhaitée : {c['date_livraison']:%d/%m/%Y}", align="R")
    pdf.ln(3)
    ligne(f"Fournisseur : {fournisseur['nom']}", 11, "B")
    ligne(f"{fournisseur['ville']}  {fournisseur['telephone']}")
    ligne(f"Destination : {chantier or 'Cabinet (frais généraux)'}")
    pdf.ln(4)
    pdf.set_font("Helvetica", "B", 10)
    for largeur, titre in ((75, "Désignation"), (30, "Unité"), (25, "Quantité"), (30, "Prix unitaire"), (30, "Total")):
        pdf.cell(largeur, 8, lat(titre), border=1)
    pdf.ln()
    pdf.set_font("Helvetica", "", 10)
    total = 0.0
    for _, lg in lignes.iterrows():
        montant = float(lg["quantite"]) * float(lg["prix_unitaire"])
        total += montant
        for largeur, texte, al in ((75, str(lg["materiau"])[:38], "L"), (30, str(lg["unite"])[:16], "L"), (25, f"{lg['quantite']:g}", "R"),
                                   (30, fcfa(lg["prix_unitaire"]), "R"), (30, fcfa(montant), "R")):
            pdf.cell(largeur, 8, lat(texte), border=1, align=al)
        pdf.ln()
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(160, 9, "TOTAL", border=1, align="R")
    pdf.cell(30, 9, lat(fcfa(total)), border=1, align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(6)
    if c["valide_par"]:
        ligne(f"Commande validée par {c['valide_par']} le {c['date_validation']:%d/%m/%Y}.")
    if c["notes"]:
        ligne(f"Notes : {c['notes']}")
    return bytes(pdf.output())


def formulaire_reglements(data: dict, ns: str = "ach") -> None:
    """Règlement d'un fournisseur : une facture précise ou le solde antérieur."""
    if not ecriture_autorisee(["reglements_fournisseurs", "depenses"]):
        st.info("Votre rôle ne permet pas d'enregistrer des règlements (réservé à la comptabilité).")
        return
    det = dettes_fournisseurs(data)
    fr = data["fournisseurs"].set_index("id")
    dus = det[det["dette"] > 0.5]
    if dus.empty:
        st.success("Aucune dette fournisseur à régler.")
        return
    fid = st.selectbox("Fournisseur à payer", list(dus.index), key=cle(f"{ns}_reg_fr"),
                       format_func=lambda i: f"{fr.at[i, 'nom']} | dette {fcfa(dus.at[i, 'dette'])}")
    sff = situation_factures_fournisseurs(data)
    ouvertes = sff[(sff["fournisseur_id"] == fid) & (sff["reste"] > 0.5) & (sff["statut"] != "Annulée")].sort_values("date_echeance")
    reste_ouv = ouverture_restante(data, fid)
    options = list(ouvertes["id"]) + ([""] if reste_ouv > 0.5 else [])
    if not options:
        st.info("Aucune facture ni solde antérieur à régler pour ce fournisseur.")
        return
    mo = ouvertes.set_index("id")

    def libelle(i):
        if i == "":
            return f"Solde antérieur | reste {fcfa(reste_ouv)}"
        return f"Facture {mo.at[i, 'reference']} | échéance {mo.at[i, 'date_echeance']:%d/%m/%Y} | reste {fcfa(mo.at[i, 'reste'])}"
    cible = st.selectbox("Règlement de", options, format_func=libelle, key=cle(f"{ns}_reg_obj_{fid}"))
    maxi = reste_ouv if cible == "" else float(mo.at[cible, "reste"])
    noms_ch = data["chantiers"].set_index("id")["nom"]
    with st.form(cle(f"{ns}_form_reglement_{fid}_{cible}")):
        a, b, c = st.columns(3)
        montant = a.number_input(f"Montant payé ({DEVISE})", min_value=0, value=int(maxi), step=10000)
        quand = b.date_input("Date du paiement", date.today(), max_value=date.today(), format="DD/MM/YYYY")
        mode = c.selectbox("Mode de paiement", MODES_REGLEMENT)
        a, b = st.columns(2)
        ref = a.text_input("Référence du paiement", max_chars=40)
        lien = b.selectbox("Imputer au projet (solde antérieur)", [""] + list(noms_ch.index), disabled=cible != "",
                           format_func=lambda i: "Frais généraux" if i == "" else f"{i} | {noms_ch[i]}")
        if st.form_submit_button("Enregistrer le règlement", type="primary"):
            executer(lambda d: regler_fournisseur(d, fid, cible, float(montant), quand, mode, nettoyer_saisie(espaces(ref), 40), lien if cible == "" else ""),
                     f"Règlement de {fcfa(montant)} à {fr.at[fid, 'nom']}", "Règlement enregistré.", ["reglements_fournisseurs", "depenses"], permission="achats.regler")


def page_achats() -> None:
    data = charger()
    entete_page("Achats", "Demandes de prix, commandes, réceptions, stocks, factures et dettes fournisseurs", data)
    auj = pd.Timestamp(date.today())
    moi = utilisateur_courant()
    valideur = moi["role"] in ("Administrateur", "Gestionnaire")
    fr = data["fournisseurs"]
    noms_fr = fr.set_index("id")["nom"]
    noms_ch = data["chantiers"].set_index("id")["nom"]
    sc = situation_commandes(data)
    sff = situation_factures_fournisseurs(data)
    det = dettes_fournisseurs(data)
    stk = stock_actuel(data)
    k = st.columns(5)
    a_valider = sc[sc["statut"] == "Soumise"]
    en_cours = sc[(sc["statut"] == "Validée") & (sc["statut_reception"] != "Reçue")]
    echues = sff[sff["statut_paiement"] == "En retard"]
    with k[0]:
        carte_kpi("📝", JAUNE if len(a_valider) else BLEU, "Commandes à valider", str(len(a_valider)))
    with k[1]:
        carte_kpi("🚚", VIOLET, "Commandes en cours", str(len(en_cours)), f'<span class="kpi-sous">{int(sc["livraison_en_retard"].sum())} en retard de livraison</span>')
    with k[2]:
        carte_kpi("🧾", JAUNE, "Dettes fournisseurs", court(det["dette"].clip(lower=0).sum()), f'<span class="kpi-sous">dont {court(echues["reste"].sum())} échues</span>', None, DEVISE)
    with k[3]:
        carte_kpi("📦", AQUA, "Valeur du stock", court(stk["valeur"].sum()) if len(stk) else "0", "", None, DEVISE)
    with k[4]:
        carte_kpi("📌", BLEU, "Engagé non payé", court(sc[sc["statut"] == "Validée"]["engage_restant"].sum()), "", None, DEVISE)

    t0, t1, t2, t3, t4, t5, t6, t7 = st.tabs(["Vue d'ensemble", "Demandes de prix", "Commandes", "Réceptions", "Stock",
                                              "Factures fournisseurs", "Dettes et règlements", "Prix et historique"])

    with t0:
        st.markdown("**Commandes à valider**")
        tableau(a_valider, montants=("montant",), dates=("date",), id="N°", fournisseur="Fournisseur", chantier_id="Projet", date="Date", montant="Montant")
        st.markdown("**Livraisons en retard**")
        tableau(sc[sc["livraison_en_retard"]], montants=("montant",), dates=("date_livraison",), numero="Commande", fournisseur="Fournisseur",
                chantier_id="Projet", date_livraison="Prévue le", statut_reception="Réception", montant="Montant")
        st.markdown("**Factures fournisseurs échues**")
        tableau(echues.sort_values("jours_retard", ascending=False), montants=("reste",), dates=("date_echeance",), reference="Facture", fournisseur="Fournisseur",
                reste="Reste dû", date_echeance="Échéance", jours_retard="Jours de retard")
        ecart = sc[sc["ecart_facture_recu"] > 0.5]
        if len(ecart):
            st.warning(f"{len(ecart)} commande(s) facturée(s) pour plus que la valeur réceptionnée : vérifiez les livraisons avant de payer.")
            tableau(ecart, montants=("facture", "montant_recu", "ecart_facture_recu"), numero="Commande", fournisseur="Fournisseur", facture="Facturé",
                    montant_recu="Valeur reçue", ecart_facture_recu="Facturé non reçu")

    with t1:
        dm = data["demandes_prix"]
        peut_dm = ecriture_autorisee(["demandes_prix", "offres_prix", "commandes", "lignes_commande"])
        if peut_dm:
            with st.expander("Nouvelle demande de prix", expanded=dm.empty):
                with st.form(cle("form_dp")):
                    x, y, z = st.columns(3)
                    mat = x.text_input("Matériau ou prestation *", max_chars=80)
                    unite = y.text_input("Unité *", max_chars=30, placeholder="sac (50 kg), m3, barre…")
                    qte = z.number_input("Quantité *", min_value=0.0, value=0.0, step=1.0)
                    x, y, z = st.columns(3)
                    ch = x.selectbox("Projet", [""] + list(noms_ch.index), format_func=lambda i: "Aucun (cabinet)" if i == "" else f"{i} | {noms_ch[i]}")
                    limite = y.date_input("Réponse souhaitée avant le", date.today() + timedelta(days=7), min_value=date.today(), format="DD/MM/YYYY")
                    notes = z.text_input("Précisions", max_chars=200)
                    if st.form_submit_button("Créer la demande", type="primary"):
                        mat_, unite_ = espaces(mat), espaces(unite)
                        if not RE_MATERIAU.fullmatch(mat_):
                            st.error("Matériau : 2 à 80 caractères (lettres, chiffres, espaces et & ' . , ( ) / % + -).")
                        elif not RE_UNITE.fullmatch(unite_):
                            st.error("Unité invalide (30 caractères maximum).")
                        elif qte <= 0:
                            st.error("La quantité doit être positive.")
                        else:
                            modifier(lambda d: ajouter(d, "demandes_prix", "DP", {"chantier_id": ch, "materiau": mat_, "unite": unite_, "quantite": qte, "date": date.today(),
                                                                                     "date_limite": limite, "statut": "Ouverte", "notes": nettoyer_saisie(espaces(notes), 200)}) and ["demandes_prix"],
                                     action=f"Demande de prix : {mat_}")
                            flash("Demande de prix créée.")
        else:
            st.caption("Lecture seule : votre rôle ne permet pas de créer des demandes de prix.")
        if dm.empty:
            st.info("Aucune demande de prix.")
        else:
            nb_offres = data["offres_prix"][data["offres_prix"]["statut"] != "Annulée"].groupby("demande_id").size()
            vue = dm.assign(nb=dm["id"].map(nb_offres).fillna(0).astype(int), lieu=dm["chantier_id"].map(noms_ch).fillna("Cabinet")).sort_values("date", ascending=False)
            tableau(vue, dates=("date", "date_limite"), id="N°", materiau="Matériau", unite="Unité", quantite="Quantité", lieu="Projet", date="Créée le",
                    date_limite="Réponse avant", nb="Offres", statut="Statut")
            md = dm.set_index("id")
            did = st.selectbox("Demande à étudier", list(md.index), key=cle("dp_sel"),
                               format_func=lambda i: f"{i} | {md.at[i, 'materiau']} | {md.at[i, 'quantite']:g} {md.at[i, 'unite']} | {md.at[i, 'statut']}")
            m = md.loc[did]
            comp = comparatif_offres(data, did)
            st.markdown(f"**Comparatif des offres : {m['materiau']} ({m['quantite']:g} {m['unite']})**")
            tableau(comp, montants=("prix_unitaire", "total"), rang="Rang", fournisseur="Fournisseur", prix_unitaire="Prix unitaire", total="Total",
                    delai_jours="Délai (j)", ecart_pct="Écart vs moins cher (%)", statut="Statut")
            if m["statut"] == "Ouverte" and peut_dm:
                actifs = fr[fr["statut"] != "Suspendu"]
                x, y = st.columns(2)
                with x:
                    with st.form(cle(f"form_offre_{did}")):
                        fo = st.selectbox("Fournisseur", list(actifs["id"]), format_func=lambda i: noms_fr[i]) if len(actifs) else None
                        pu = st.number_input(f"Prix unitaire ({DEVISE})", min_value=0, step=100)
                        dl = st.number_input("Délai de livraison (jours)", min_value=0, max_value=365, value=3)
                        if st.form_submit_button("Enregistrer l'offre") and fo:
                            if pu <= 0:
                                st.error("Le prix unitaire doit être positif.")
                            elif (comp["fournisseur_id"] == fo).any():
                                st.error("Ce fournisseur a déjà remis une offre pour cette demande.")
                            else:
                                modifier(lambda d: ajouter(d, "offres_prix", "OF", {"demande_id": did, "fournisseur_id": fo, "prix_unitaire": pu, "delai_jours": dl,
                                                                                    "date_offre": date.today(), "statut": "Reçue"}) and ["offres_prix"],
                                         action=f"Offre de {noms_fr[fo]} pour {did}")
                                flash("Offre enregistrée.")
                with y:
                    if len(actifs):
                        sol = st.selectbox("Solliciter un fournisseur par WhatsApp", list(actifs["id"]), format_func=lambda i: noms_fr[i], key=cle(f"dp_wa_{did}"))
                        msg = (f"Bonjour, ici {CABINET['nom']}. Pouvez-vous nous communiquer votre meilleur prix et votre délai pour "
                               f"{m['quantite']:g} {m['unite']} de {m['materiau']} ? Réponse souhaitée avant le {m['date_limite']:%d/%m/%Y}. Merci.")
                        lien = lien_whatsapp(fr.set_index("id").at[sol, "telephone"], msg)
                        if lien:
                            st.link_button("Envoyer la demande", lien)
                    if len(comp):
                        choix = st.selectbox("Offre à retenir", list(comp["id"]), key=cle(f"dp_ret_{did}"),
                                             format_func=lambda i: f"{comp.set_index('id').at[i, 'fournisseur']} | {fcfa(comp.set_index('id').at[i, 'total'])}")
                        if ecriture_autorisee(["commandes", "lignes_commande"]) and st.button("Retenir et créer le bon de commande", type="primary", key=cle(f"dp_btn_{did}")):
                            executer(lambda d: commande_depuis_offre(d, choix, moi["nom"]), "Offre retenue", "Bon de commande créé (brouillon) : à soumettre puis valider.",
                                     ["demandes_prix", "offres_prix", "commandes", "lignes_commande"])
                if st.checkbox("Confirmer l'annulation de la demande", key=cle(f"dp_ca_{did}")) and st.button("Annuler la demande", key=cle(f"dp_can_{did}")):
                    def annule_dm(d):
                        maj(d, "demandes_prix", did, {"statut": "Annulée"})
                        for oid in d["offres_prix"][d["offres_prix"]["demande_id"] == did]["id"]:
                            maj(d, "offres_prix", oid, {"statut": "Annulée"})
                        return ["demandes_prix", "offres_prix"]
                    modifier(annule_dm, action=f"Demande de prix {did} annulée")
                    flash("Demande annulée.")

    with t2:
        cmd = data["commandes"]
        peut_cm = ecriture_autorisee(["commandes", "lignes_commande"])
        if peut_cm:
            with st.expander("Nouvelle commande", expanded=cmd.empty):
                actifs = fr[fr["statut"] != "Suspendu"]
                if actifs.empty:
                    st.info("Aucun fournisseur disponible.")
                else:
                    fo = st.selectbox("Fournisseur", list(actifs["id"]), format_func=lambda i: noms_fr[i], key=cle("cm_fr"))
                    cat = data["materiaux"][data["materiaux"]["fournisseur_id"] == fo]
                    options = list(cat["id"]) + [""]
                    mm = cat.set_index("id")
                    choix = st.selectbox("Matériau du catalogue", options, key=cle(f"cm_mat_{fo}"),
                                         format_func=lambda i: "Autre matériau (saisie libre)" if i == "" else f"{mm.at[i, 'materiau']} | {fcfa(mm.at[i, 'prix_unitaire'])} / {mm.at[i, 'unite']}")
                    with st.form(cle(f"form_cm_{fo}_{choix}")):
                        x, y, z = st.columns(3)
                        mat = x.text_input("Matériau *", mm.at[choix, "materiau"] if choix else "", max_chars=80)
                        unite = y.text_input("Unité *", mm.at[choix, "unite"] if choix else "", max_chars=30)
                        qte = z.number_input("Quantité *", min_value=0.0, value=0.0, step=1.0)
                        x, y, z = st.columns(3)
                        pu = x.number_input(f"Prix unitaire ({DEVISE}) *", min_value=0, value=int(mm.at[choix, "prix_unitaire"]) if choix else 0, step=100)
                        ch = y.selectbox("Projet", [""] + list(noms_ch.index), format_func=lambda i: "Aucun (cabinet)" if i == "" else f"{i} | {noms_ch[i]}")
                        delai = int(fr.set_index("id").at[fo, "delai_jours"])
                        liv = z.date_input("Livraison souhaitée", date.today() + timedelta(days=max(delai, 1)), min_value=date.today(), format="DD/MM/YYYY")
                        notes = st.text_input("Notes", max_chars=200)
                        if st.form_submit_button("Créer la commande (brouillon)", type="primary"):
                            mat_, unite_ = espaces(mat), espaces(unite)
                            if not RE_MATERIAU.fullmatch(mat_):
                                st.error("Matériau : 2 à 80 caractères (lettres, chiffres, espaces et & ' . , ( ) / % + -).")
                            elif not RE_UNITE.fullmatch(unite_):
                                st.error("Unité invalide (30 caractères maximum).")
                            elif qte <= 0 or pu <= 0:
                                st.error("La quantité et le prix unitaire doivent être positifs.")
                            else:
                                def creer_cm(d):
                                    cid = ajouter(d, "commandes", "CM", {"fournisseur_id": fo, "chantier_id": ch, "date": date.today(), "date_livraison": liv,
                                                                          "statut": "Brouillon", "cree_par": moi["nom"], "notes": nettoyer_saisie(espaces(notes), 200)})
                                    ajouter(d, "lignes_commande", "LC", {"commande_id": cid, "materiau": mat_, "unite": unite_, "quantite": qte, "prix_unitaire": pu})
                                    return ["commandes", "lignes_commande"]
                                modifier(creer_cm, action=f"Commande créée ({noms_fr[fo]})")
                                flash("Commande créée en brouillon : ajoutez des lignes puis soumettez-la.")
        else:
            st.caption("Lecture seule : votre rôle ne permet pas de créer des commandes.")
        if cmd.empty:
            st.info("Aucune commande.")
        else:
            f1, f2 = st.columns(2)
            filtre = f1.multiselect("Statut", STATUTS_COMMANDE, key=cle("cm_filtre"))
            vue = sc[sc["statut"].isin(filtre)] if filtre else sc
            tableau(vue.sort_values("date", ascending=False), montants=("montant", "facture", "paye"), dates=("date", "date_livraison"), id="N°", numero="Numéro",
                    fournisseur="Fournisseur", chantier_id="Projet", date="Date", date_livraison="Livraison", statut="Statut", statut_reception="Réception",
                    montant="Montant", facture="Facturé", paye="Payé")
            mc = sc.set_index("id")
            cid = st.selectbox("Commande à traiter", list(mc.index), key=cle("cm_sel"),
                               format_func=lambda i: f"{mc.at[i, 'numero'] or i} | {mc.at[i, 'fournisseur']} | {fcfa(mc.at[i, 'montant'])} | {mc.at[i, 'statut']}")
            c = mc.loc[cid]
            lg = data["lignes_commande"][data["lignes_commande"]["commande_id"] == cid]
            recu = data["receptions_materiaux"].groupby("ligne_id")["quantite"].sum()
            lg = lg.assign(total=lg["quantite"] * lg["prix_unitaire"], recu=lg["id"].map(recu).fillna(0.0))
            tableau(lg, montants=("prix_unitaire", "total"), materiau="Matériau", unite="Unité", quantite="Commandé", recu="Reçu", prix_unitaire="Prix unitaire", total="Total")
            if c["statut"] == "Validée" and c["engage_restant"] > 0.5:
                st.caption(f"Engagement restant à payer : {fcfa(c['engage_restant'])} (imputé au coût réel du projet).")
            brut = data["commandes"].set_index("id").loc[cid]
            if c["statut"] == "Validée":
                fournisseur = fr.set_index("id").loc[c["fournisseur_id"]]
                st.download_button("Bon de commande (PDF)", bon_commande_pdf(brut, lg, fournisseur, noms_ch.get(c["chantier_id"], "")),
                                   file_name=f"{c['numero']}.pdf", mime="application/pdf", key=cle(f"cm_pdf_{cid}"))
            if peut_cm and c["statut"] == "Brouillon":
                with st.expander("Modifier le brouillon"):
                    with st.form(cle(f"form_ligne_{cid}")):
                        x, y, z, w = st.columns(4)
                        mat = x.text_input("Matériau", max_chars=80)
                        unite = y.text_input("Unité", max_chars=30)
                        qte = z.number_input("Quantité", min_value=0.0, value=0.0, step=1.0)
                        pu = w.number_input(f"Prix unitaire ({DEVISE})", min_value=0, step=100)
                        if st.form_submit_button("Ajouter la ligne"):
                            mat_, unite_ = espaces(mat), espaces(unite)
                            if not RE_MATERIAU.fullmatch(mat_) or not RE_UNITE.fullmatch(unite_):
                                st.error("Matériau ou unité invalide.")
                            elif qte <= 0 or pu <= 0:
                                st.error("La quantité et le prix unitaire doivent être positifs.")
                            else:
                                executer(lambda d: ("" if d["commandes"].set_index("id").at[cid, "statut"] == "Brouillon" else "La commande n'est plus modifiable.")
                                         or ajouter(d, "lignes_commande", "LC", {"commande_id": cid, "materiau": mat_, "unite": unite_, "quantite": qte, "prix_unitaire": pu}) and "",
                                         f"Ligne ajoutée à {cid}", "Ligne ajoutée.", ["lignes_commande"])
                    if len(lg):
                        ligne_sup = st.selectbox("Ligne à supprimer", list(lg["id"]), key=cle(f"cm_ls_{cid}"), format_func=lambda i: lg.set_index("id").at[i, "materiau"])
                        if st.button("Supprimer la ligne", key=cle(f"cm_lsb_{cid}")):
                            modifier(lambda d: (supprimer(d, "lignes_commande", ligne_sup), ["lignes_commande"])[1], action=f"Ligne {ligne_sup} supprimée")
                            flash("Ligne supprimée.")
                    if len(lg) and st.button("Soumettre pour validation", key=cle(f"cm_sub_{cid}")):
                        modifier(lambda d: maj(d, "commandes", cid, {"statut": "Soumise"}) or ["commandes"], action=f"Commande {cid} soumise")
                        flash("Commande soumise pour validation.")
            if c["statut"] in ("Brouillon", "Soumise"):
                if valideur:
                    forcer = st.checkbox("Valider malgré le dépassement du budget du projet", key=cle(f"cm_force_{cid}"))
                    x, y = st.columns(2)
                    if x.button("✅ Valider la commande", type="primary", key=cle(f"cm_val_{cid}")):
                        executer(lambda d: valider_commande(d, cid, moi["nom"], None, forcer), f"Commande {cid} validée", "Commande validée : le coût est engagé sur le projet.",
                                 ["commandes", "depenses"], permission="achats.valider")
                    if y.button("Refuser", key=cle(f"cm_ref_{cid}")):
                        modifier(lambda d: maj(d, "commandes", cid, {"statut": "Refusée"}) or ["commandes"], action=f"Commande {cid} refusée", permission="achats.valider")
                        flash("Commande refusée.")
                else:
                    st.caption("La validation est réservée à la direction (Administrateur ou Gestionnaire).")
            if peut_cm and c["statut"] in ("Brouillon", "Soumise", "Validée"):
                if st.checkbox("Confirmer l'annulation de la commande", key=cle(f"cm_ac_{cid}")) and st.button("Annuler la commande", key=cle(f"cm_an_{cid}")):
                    executer(lambda d: annuler_commande(d, cid), f"Commande {cid} annulée", "Commande annulée.", ["commandes", "depenses"])

    with t3:
        peut_rc = ecriture_autorisee(["receptions_materiaux", "mouvements_stock"])
        att = sc[(sc["statut"] == "Validée") & (sc["statut_reception"] != "Reçue")]
        if att.empty:
            st.success("Toutes les commandes validées ont été reçues.")
        elif not peut_rc:
            st.caption("Lecture seule : votre rôle ne permet pas d'enregistrer des réceptions.")
        else:
            ma_rc = att.set_index("id")
            rc_c = st.selectbox("Commande reçue", list(ma_rc.index), key=cle("rc_cmd"),
                                format_func=lambda i: f"{ma_rc.at[i, 'numero']} | {ma_rc.at[i, 'fournisseur']} | {ma_rc.at[i, 'taux_reception']:.0f} % reçu")
            lg = data["lignes_commande"][data["lignes_commande"]["commande_id"] == rc_c]
            recu = data["receptions_materiaux"].groupby("ligne_id")["quantite"].sum()
            lg = lg.assign(recu=lg["id"].map(recu).fillna(0.0))
            lg = lg.assign(reste=lg["quantite"] - lg["recu"])
            lg = lg[lg["reste"] > 1e-9]
            ml = lg.set_index("id")
            rc_l = st.selectbox("Ligne", list(ml.index), key=cle(f"rc_ligne_{rc_c}"),
                                format_func=lambda i: f"{ml.at[i, 'materiau']} | reste {ml.at[i, 'reste']:g} {ml.at[i, 'unite']}")
            with st.form(cle(f"form_rc_{rc_l}")):
                x, y = st.columns(2)
                qte = x.number_input("Quantité reçue", min_value=0.0, value=float(ml.at[rc_l, "reste"]), step=1.0)
                quand = y.date_input("Date de réception", date.today(), max_value=date.today(), format="DD/MM/YYYY")
                direct = st.checkbox("Livraison directe sur le projet (sans passer par le stock)", disabled=not bool(ma_rc.at[rc_c, "chantier_id"]))
                obs = st.text_input("Observations (état, manquants…)", max_chars=200)
                if st.form_submit_button("Enregistrer la réception", type="primary"):
                    executer(lambda d: enregistrer_reception(d, rc_l, float(qte), quand, moi["nom"], nettoyer_saisie(espaces(obs), 200), direct),
                             f"Réception sur {rc_c}", "Réception enregistrée.", ["receptions_materiaux", "mouvements_stock"])
        rcp = data["receptions_materiaux"]
        if len(rcp):
            st.markdown("**Historique des réceptions**")
            lgc = data["lignes_commande"].set_index("id")
            vue = rcp.assign(materiau=rcp["ligne_id"].map(lgc["materiau"]), unite=rcp["ligne_id"].map(lgc["unite"]),
                             commande=rcp["commande_id"].map(data["commandes"].set_index("id")["numero"])).sort_values("date", ascending=False)
            tableau(vue.head(300), dates=("date",), date="Date", commande="Commande", materiau="Matériau", quantite="Quantité", unite="Unité", auteur="Reçu par", observations="Observations")

    with t4:
        if stk.empty:
            st.info("Aucun mouvement de stock : le stock se remplit à chaque réception.")
        else:
            tableau(stk.sort_values("materiau"), montants=("pmp", "valeur"), materiau="Matériau", unite="Unité", entrees="Entrées", sorties="Sorties", stock="En stock",
                    pmp="Prix moyen pondéré", valeur="Valeur du stock")
            if ecriture_autorisee(["mouvements_stock"]):
                dispo = stk[stk["stock"] > 1e-9].reset_index(drop=True)
                if len(dispo):
                    with st.expander("Sortie de stock vers un projet"):
                        idx = st.selectbox("Matériau", list(dispo.index), key=cle("st_mat"),
                                           format_func=lambda i: f"{dispo.at[i, 'materiau']} | {dispo.at[i, 'stock']:g} {dispo.at[i, 'unite']}")
                        with st.form(cle(f"form_sortie_{idx}")):
                            x, y, z = st.columns(3)
                            qte = x.number_input("Quantité sortie", min_value=0.0, value=0.0, step=1.0)
                            ch = y.selectbox("Projet destinataire *", list(noms_ch.index), format_func=lambda i: f"{i} | {noms_ch[i]}") if len(noms_ch) else None
                            quand = z.date_input("Date", date.today(), max_value=date.today(), format="DD/MM/YYYY")
                            notes = st.text_input("Notes", max_chars=200)
                            if st.form_submit_button("Enregistrer la sortie", type="primary"):
                                if not ch:
                                    st.error("Choisissez le projet destinataire.")
                                else:
                                    executer(lambda d: sortie_stock(d, dispo.at[idx, "materiau"], dispo.at[idx, "unite"], float(qte), quand, ch, moi["nom"], nettoyer_saisie(espaces(notes), 200)),
                                             "Sortie de stock", "Sortie enregistrée.", ["mouvements_stock"])
        mv = data["mouvements_stock"]
        if len(mv):
            st.markdown("**Mouvements récents**")
            tableau(mv.sort_values("date", ascending=False).head(200), dates=("date",), date="Date", type="Type", materiau="Matériau", unite="Unité", quantite="Quantité",
                    chantier_id="Projet", auteur="Par", notes="Notes")

    with t5:
        peut_ff = ecriture_autorisee(["factures_fournisseurs", "depenses"])
        if peut_ff and len(fr):
            with st.expander("Enregistrer une facture fournisseur", expanded=sff.empty):
                fo = st.selectbox("Fournisseur", list(fr["id"]), format_func=lambda i: noms_fr[i], key=cle("ff_fr"))
                cm_f = sc[(sc["fournisseur_id"] == fo) & (sc["statut"] == "Validée")]
                cm_f = cm_f[cm_f["montant"] - cm_f["facture"] > 0.5]
                mcf = cm_f.set_index("id")
                cmd_sel = st.selectbox("Commande concernée", [""] + list(mcf.index), key=cle(f"ff_cmd_{fo}"),
                                       format_func=lambda i: "Aucune (achat sans bon de commande)" if i == "" else f"{mcf.at[i, 'numero']} | reste à facturer {fcfa(mcf.at[i, 'montant'] - mcf.at[i, 'facture'])}")
                defaut = int(mcf.at[cmd_sel, "montant"] - mcf.at[cmd_sel, "facture"]) if cmd_sel else 0
                with st.form(cle(f"form_ff_{fo}_{cmd_sel}")):
                    x, y, z = st.columns(3)
                    ref = x.text_input("N° de la facture du fournisseur *", max_chars=40)
                    quand = y.date_input("Date de la facture", date.today(), max_value=date.today(), format="DD/MM/YYYY")
                    ech = z.date_input("Échéance", date.today() + timedelta(days=30), format="DD/MM/YYYY")
                    x, y, z = st.columns(3)
                    montant = x.number_input(f"Montant TTC ({DEVISE})", min_value=0, value=defaut, step=10000)
                    ch = y.selectbox("Projet", [""] + list(noms_ch.index), disabled=bool(cmd_sel), format_func=lambda i: "Frais généraux" if i == "" else f"{i} | {noms_ch[i]}")
                    cat = z.selectbox("Catégorie (sans commande)", CATEGORIES_DEPENSE, disabled=bool(cmd_sel))
                    notes = st.text_input("Notes", max_chars=200)
                    if st.form_submit_button("Enregistrer la facture", type="primary"):
                        executer(lambda d: enregistrer_facture_fournisseur(d, fo, cmd_sel, ref, quand, ech, float(montant), ch, nettoyer_saisie(espaces(notes), 200), cat),
                                 f"Facture fournisseur {espaces(ref)}", "Facture enregistrée.", ["factures_fournisseurs", "depenses"])
        elif not peut_ff:
            st.caption("Lecture seule : l'enregistrement des factures fournisseurs est réservé à la comptabilité.")
        if sff.empty:
            st.info("Aucune facture fournisseur.")
        else:
            filtre = st.multiselect("Statut de paiement", ["À payer", "Partielle", "En retard", "Payée", "Annulée"], key=cle("ff_filtre"))
            vue = sff[sff["statut_paiement"].isin(filtre)] if filtre else sff
            tableau(vue.sort_values("date_facture", ascending=False), montants=("montant_ttc", "paye", "reste"), dates=("date_facture", "date_echeance"), reference="Facture",
                    fournisseur="Fournisseur", numero_commande="Commande", date_facture="Date", date_echeance="Échéance", montant_ttc="Montant TTC", paye="Payé",
                    reste="Reste dû", statut_paiement="Statut")
            actives_ff = sff[sff["statut"] != "Annulée"]
            if peut_ff and len(actives_ff):
                with st.expander("Annuler une facture fournisseur"):
                    ma_ff = actives_ff.set_index("id")
                    ffid = st.selectbox("Facture", list(ma_ff.index), key=cle("ff_ann"), format_func=lambda i: f"{ma_ff.at[i, 'reference']} | {ma_ff.at[i, 'fournisseur']} | {fcfa(ma_ff.at[i, 'montant_ttc'])}")
                    if st.checkbox("Je confirme l'annulation", key=cle("ff_ann_ok")) and st.button("Annuler la facture", key=cle("ff_ann_btn")):
                        executer(lambda d: annuler_facture_fournisseur(d, ffid), f"Facture fournisseur {ffid} annulée", "Facture annulée.", ["factures_fournisseurs", "depenses"])

    with t6:
        tab = det.assign(nom=det.index.map(noms_fr)).reset_index()
        tableau(tab.sort_values("dette", ascending=False), montants=("ouverture", "factures", "reglements", "dette"), id="N°", nom="Fournisseur",
                ouverture="Solde d'ouverture", factures="Factures", reglements="Règlements", dette="Dette actuelle")
        st.caption("Dette = solde d'ouverture + factures non annulées - règlements. Elle est recalculée automatiquement.")
        st.markdown("**Enregistrer un règlement**")
        formulaire_reglements(data, "ach")
        rg = data["reglements_fournisseurs"]
        if len(rg):
            st.markdown("**Historique des règlements**")
            ffm = data["factures_fournisseurs"].set_index("id")["reference"]
            vue = rg.assign(fournisseur=rg["fournisseur_id"].map(noms_fr), facture=rg["facture_id"].map(ffm).fillna("Solde antérieur")).sort_values("date", ascending=False)
            tableau(vue.head(300), montants=("montant",), dates=("date",), id="N°", date="Date", fournisseur="Fournisseur", facture="Facture", montant="Montant",
                    mode="Mode", reference="Référence", statut="Statut")
            actifs_rg = rg[rg["statut"] != "Annulé"]
            if len(actifs_rg) and ecriture_autorisee(["reglements_fournisseurs", "depenses"]):
                with st.expander("Annuler un règlement"):
                    mr = actifs_rg.set_index("id")
                    rid = st.selectbox("Règlement", list(mr.index), key=cle("rg_ann"),
                                       format_func=lambda i: f"{i} | {mr.at[i, 'date']:%d/%m/%Y} | {noms_fr.get(mr.at[i, 'fournisseur_id'], '?')} | {fcfa(mr.at[i, 'montant'])}")
                    if st.checkbox("Je confirme l'annulation", key=cle("rg_ann_ok")) and st.button("Annuler le règlement", key=cle("rg_ann_btn")):
                        executer(lambda d: annuler_reglement(d, rid), f"Règlement {rid} annulé", "Règlement annulé : la dette et l'engagement sont rétablis.",
                                 ["reglements_fournisseurs", "depenses"])

    with t7:
        st.markdown("**Prix réellement commandés, par matériau et fournisseur**")
        hp = historique_prix(data)
        tableau(hp, montants=("dernier_prix", "prix_moyen", "prix_min"), dates=("derniere_date",), materiau="Matériau", unite="Unité", fournisseur="Fournisseur",
                nb="Lignes", dernier_prix="Dernier prix", prix_moyen="Prix moyen pondéré", prix_min="Prix minimum", derniere_date="Dernière commande")
        st.caption("Le comparateur du catalogue (prix annoncés) se trouve dans Fournisseurs > Comparateur de prix.")
        st.markdown("**Historique des achats par projet**")
        ap = achats_par_chantier(data)
        if ap.empty:
            st.info("Aucune commande validée rattachée à un projet.")
        else:
            ids = ["Tous"] + sorted(ap["chantier_id"].unique())
            sel = st.selectbox("Projet", ids, key=cle("ap_ch"), format_func=lambda i: "Tous les projets" if i == "Tous" else f"{i} | {noms_ch.get(i, '?')}")
            vue = ap if sel == "Tous" else ap[ap["chantier_id"] == sel]
            a, b, c, d_ = st.columns(4)
            a.metric("Commandé", court(vue["montant"].sum()), border=True)
            b.metric("Reçu", court(vue["montant_recu"].sum()), border=True)
            c.metric("Facturé", court(vue["facture"].sum()), border=True)
            d_.metric("Payé", court(vue["paye"].sum()), border=True)
            vue = vue.assign(lieu=vue["chantier_id"].map(noms_ch).fillna("?"))
            tableau(vue.sort_values("date", ascending=False), montants=("montant", "montant_recu", "facture", "paye", "engage_restant"), dates=("date",), numero="Commande",
                    lieu="Projet", fournisseur="Fournisseur", date="Date", montant="Commandé", montant_recu="Reçu", facture="Facturé", paye="Payé",
                    engage_restant="Engagé non payé", statut_reception="Réception")
            if sel != "Tous":
                bc = budgets_chantiers(data).set_index("id")
                if sel in bc.index:
                    b_ = bc.loc[sel]
                    st.info(f"Budget révisé {fcfa(b_['budget_revise'])} | payé {fcfa(b_['payees'])} | engagé {fcfa(b_['engagees'])} | reste à engager {fcfa(b_['reste_a_engager'])}")


# ---------------------------------------------------------------- ÉQUIPE
def page_equipe() -> None:
    data = charger()
    entete_page("Équipe", "Membres du cabinet, intervenants externes et charge de travail", data)
    eq, ch, tk = data["equipe"], suivi_chantiers(data), data["taches"]
    actifs = ch[ch["etat"].isin(["Dans les délais", "À risque", "En retard", "À venir"])]
    ouvertes = tk[tk["statut"] != "Terminé"]
    stats = []
    for _, m in eq.iterrows():
        mes = actifs[actifs["responsable"] == m["nom"]]
        stats.append({"nom": m["nom"], "chantiers": len(mes), "retards": int((mes["etat"] == "En retard").sum()),
                      "taches": int((ouvertes["responsable"] == m["nom"]).sum())})
    stats = pd.DataFrame(stats, columns=["nom", "chantiers", "retards", "taches"]).set_index("nom")
    k = st.columns(4)
    with k[0]:
        carte_kpi("👥", BLEU, "Membres actifs", str(int((eq["actif"] != "non").sum())))
    with k[1]:
        carte_kpi("🏗️", VIOLET, "Projets en cours", str(len(actifs)))
    with k[2]:
        carte_kpi("📝", JAUNE, "Tâches ouvertes", str(len(ouvertes)))
    with k[3]:
        carte_kpi("⚠️", ROUGE, "Projets en retard", str(int((actifs["etat"] == "En retard").sum())))

    t1, t2, t3, t4 = st.tabs(["Membres", "Charge de travail", "Gérer l'équipe", "Intervenants externes et affectations"])
    with t1:
        if eq.empty:
            st.info("Ajoutez les membres du cabinet dans l'onglet « Gérer l'équipe ».")
        cartes = ""
        for _, m in eq.iterrows():
            s = stats.loc[m["nom"]]
            cartes += (f'<div class="kpi" style="min-height:0"><div class="kpi-haut">{avatar_html(m["nom"], m["photo"], 52)}'
                       f'<div><div style="font-weight:700">{html.escape(m["nom"])}</div><div class="kpi-sous" style="font-size:.78rem">{html.escape(m["poste"])}'
                       f'{" · " + html.escape(m["specialite"]) if m["specialite"] else ""}</div>'
                       f'{"<div style=font-size:.72rem;color:" + VIOLET + ">🤝 Externe · " + html.escape(m["organisation"]) + "</div>" if m["type"] == "Externe" else ""}</div></div>'
                       f'<div class="kpi-sous" style="font-size:.78rem">📞 {html.escape(m["telephone"] or "-")} &nbsp; ✉️ {html.escape(m["email"] or "-")}</div>'
                       f'<div style="margin-top:8px;font-size:.8rem"><b>{int(s["chantiers"])}</b> projet(s) · <b>{int(s["taches"])}</b> tâche(s) · '
                       f'<span style="color:{ROUGE if s["retards"] else AQUA}">{int(s["retards"])} en retard</span></div></div>')
        cols = st.columns(3)
        blocs = cartes.split('<div class="kpi" style="min-height:0">')[1:]
        for i, b in enumerate(blocs):
            cols[i % 3].markdown('<div class="kpi" style="min-height:0">' + b, unsafe_allow_html=True)
        inconnus = [n for n in tous_responsables(data) if n not in set(eq["nom"])]
        if inconnus:
            st.caption("Responsables présents dans les projets ou tâches mais absents de l'équipe : " + ", ".join(inconnus))

    with t2:
        if stats.empty:
            st.info("Aucun membre.")
        else:
            with st.container(border=True):
                fig = go.Figure()
                fig.add_bar(x=stats.index, y=stats["chantiers"], name="Projets en cours", marker_color=BLEU)
                fig.add_bar(x=stats.index, y=stats["taches"], name="Tâches ouvertes", marker_color=JAUNE)
                fig.add_bar(x=stats.index, y=stats["retards"], name="Projets en retard", marker_color=ROUGE)
                fig.update_layout(barmode="group")
                graphique(fig, "Charge de travail par membre", 360)
            st.caption("Un membre avec beaucoup de projets et de tâches ouvertes est à décharger avant d'en confier un nouveau.")

    with t3:
        st.markdown("**Nouveau membre**")
        photo = st.file_uploader("Photo du membre (JPG ou PNG, facultatif)", ["jpg", "jpeg", "png"], key=cle("eq_photo"))
        if photo is not None:
            st.image(photo, width=110, caption="Aperçu")
        appartenance = st.radio("Appartenance", ["Cabinet", "Intervenant externe"], horizontal=True, key=cle("eq_appart"),
                                help="Cabinet : choisissez un nom dans la liste des personnes du cabinet. Intervenant externe (architecte, géotechnicien, bureau de contrôle...) : saisissez son nom ; il n'est jamais proposé comme responsable de projet.")
        if appartenance == "Cabinet":
            users = data["utilisateurs"]
            candidats = list(users[(users["actif"] != "non") & (~users["role"].isin(["Client", ROLE_EXTERNE]))]["nom"]) if len(users) else []
            candidats += list(data["chantiers"]["responsable"]) + list(data["taches"]["responsable"])
            deja_eq = {x.lower() for x in eq["nom"]}
            noms_cabinet = sorted({espaces(x) for x in candidats if espaces(x) and espaces(x).lower() not in deja_eq})
            AUTRE_NOM = "➕ Autre nom (saisie libre)"
            choix_nom = st.selectbox("Nom du membre du cabinet *", [""] + noms_cabinet + [AUTRE_NOM], key=cle("eq_nom_cab"),
                                     format_func=lambda x: "Choisir dans la liste..." if not x else x)
            nom_saisi = st.text_input("Nom complet du membre *", key=cle("eq_nom_libre"), max_chars=80) if choix_nom == AUTRE_NOM else ""
            nom_retenu = nom_saisi if choix_nom == AUTRE_NOM else choix_nom
            if not noms_cabinet:
                st.caption("Tous les noms connus du cabinet figurent déjà dans l'équipe : utilisez « Autre nom ».")
        else:
            nom_retenu = st.text_input("Nom de l'intervenant externe *", key=cle("eq_nom_ext"), max_chars=80, placeholder="Ex. : Dr. Kiéma Salif")
        with st.form(cle("form_membre")):
            a, b, c = st.columns(3)
            nom = nom_retenu
            ch_poste = champ_modalite(b, "Poste", "poste", data, key="eq_new", form=True)
            specialite = c.text_input("Spécialité")
            tel = a.text_input("Téléphone")
            mail = b.text_input("E-mail")
            organisation = a.text_input("Organisation (obligatoire pour un externe)", max_chars=80, placeholder="Ex. : Bureau Géotech Faso", disabled=appartenance == "Cabinet",
                                     key=cle("eq_org_cab" if appartenance == "Cabinet" else "eq_org_ext"))
            if st.form_submit_button("Ajouter le membre", type="primary"):
                if not espaces(nom):
                    st.error("Choisissez ou saisissez le nom du membre.")
                elif appartenance != "Cabinet" and not espaces(organisation):
                    st.error("Indiquez l'organisation de l'intervenant externe.")
                elif nom.strip().lower() in set(eq["nom"].str.lower()):
                    st.error("Ce membre existe déjà.")
                elif not ecriture_autorisee(["equipe"]):
                    st.error("Votre rôle ne permet pas cette modification.")
                elif verifier_nom(nom, "Particulier", "Le nom")[1] and not re.fullmatch(r"(?:Ing|Tech|Dr|M|Mme)\.? [^\W\d_][\w '’.\-]{1,70}", espaces(nom)):
                    st.error(verifier_nom(nom, "Particulier", "Le nom")[1])
                elif (ce := controler_contact(tel, mail, False))[2]:
                    st.error(ce[2])
                elif (poste := valider_modalite(ch_poste)) is None:
                    pass
                else:
                    nom, tel, mail, specialite = espaces(nom), ce[0], ce[1], espaces(specialite)[:80]
                    try:
                        jpeg = traiter_photo_membre(photo.getvalue()) if photo is not None else None
                    except ValueError as erreur:
                        st.error(str(erreur))
                        st.stop()

                    def creer(d):
                        eid = nouvel_id(d["equipe"], "EQ")
                        fichier = ecrire_photo_membre(eid, jpeg) if jpeg else ""
                        ajouter(d, "equipe", "EQ", {"id": eid, "nom": nom, "poste": poste, "telephone": tel, "email": mail,
                                                    "specialite": specialite, "actif": "oui", "photo": fichier,
                                                    "type": "Interne" if appartenance == "Cabinet" else "Externe",
                                                    "organisation": "" if appartenance == "Cabinet" else espaces(organisation)[:80]})
                        return ["equipe"]
                    modifier(creer, action=f"Membre ajouté : {nom.strip()}")
                    flash("Membre ajouté.")
        if not eq.empty:
            with st.expander("Modifier ou retirer un membre"):
                m = eq.set_index("id")
                mid = st.selectbox("Membre", list(m.index), format_func=lambda i: f"{m.at[i, 'nom']} ({m.at[i, 'poste']})", key="eq_edit")
                ligne = m.loc[mid]
                a, b = st.columns(2)
                ch_e_poste = champ_modalite(a, "Poste", "poste", data, ligne["poste"], key=f"eq_p_{mid}")
                e_spec = b.text_input("Spécialité", ligne["specialite"], key=cle(f"eq_s_{mid}"))
                e_tel = a.text_input("Téléphone", ligne["telephone"], key=cle(f"eq_t_{mid}"))
                e_mail = b.text_input("E-mail", ligne["email"], key=cle(f"eq_m_{mid}"))
                e_org = a.text_input("Organisation", ligne["organisation"], key=cle(f"eq_o_{mid}"), max_chars=80, disabled=ligne["type"] != "Externe") if ligne["type"] == "Externe" else ligne["organisation"]
                e_actif = st.toggle("Membre actif", value=ligne["actif"] != "non", key=cle(f"eq_a_{mid}"))
                p1, p2 = st.columns([1, 4], vertical_alignment="center")
                p1.markdown(avatar_html(ligne["nom"], ligne["photo"], 72), unsafe_allow_html=True)
                nouvelle = p2.file_uploader("Changer la photo (JPG ou PNG)", ["jpg", "jpeg", "png"], key=cle(f"eq_ph_{mid}"))
                retirer_photo = p2.checkbox("Retirer la photo", key=cle(f"eq_rph_{mid}")) if ligne["photo"] else False
                x, y = st.columns(2)
                if x.button("Enregistrer", type="primary", key=cle(f"eq_save_{mid}")):
                    if not ecriture_autorisee(["equipe"]):
                        st.error("Votre rôle ne permet pas cette modification.")
                        st.stop()
                    ce = controler_contact(e_tel, e_mail, False)
                    if ce[2]:
                        st.error(ce[2])
                        st.stop()
                    e_tel, e_mail, e_spec = ce[0], ce[1], espaces(e_spec)[:80]
                    if ligne["type"] == "Externe" and not espaces(e_org):
                        st.error("L'organisation d'un intervenant externe est obligatoire.")
                        st.stop()
                    e_poste = valider_modalite(ch_e_poste)
                    if e_poste is None:
                        st.stop()
                    try:
                        jpeg = traiter_photo_membre(nouvelle.getvalue()) if nouvelle is not None else None
                    except ValueError as erreur:
                        st.error(str(erreur))
                        st.stop()

                    def modif(d):
                        valeurs = {"poste": e_poste, "specialite": e_spec, "telephone": e_tel, "email": e_mail, "actif": "oui" if e_actif else "non",
                                  "organisation": espaces(e_org)[:80] if ligne["type"] == "Externe" else ""}
                        if jpeg:
                            valeurs["photo"] = ecrire_photo_membre(mid, jpeg)
                        elif retirer_photo:
                            valeurs["photo"] = ""
                        maj(d, "equipe", mid, valeurs)
                        return ["equipe"]
                    modifier(modif, action=f"Membre {ligne['nom']} modifié")
                    if jpeg or retirer_photo:
                        supprimer_photo_membre(ligne["photo"])
                    flash("Membre mis à jour.")
                if y.checkbox("Confirmer le retrait", key=cle(f"eq_c_{mid}")) and y.button("Retirer de l'équipe", key=cle(f"eq_del_{mid}")):
                    def retirer_membre(d):
                        supprimer(d, "equipe", mid)
                        for aid_ in list(d["affectations"][d["affectations"]["membre_id"] == mid]["id"]):
                            supprimer(d, "affectations", aid_)
                        return ["equipe", "affectations"]
                    modifier(retirer_membre, action=f"Membre {ligne['nom']} retiré")
                    supprimer_photo_membre(ligne["photo"])
                    flash("Membre retiré.")
        st.caption("Les comptes de connexion se gèrent dans « Administration » : l'équipe est l'annuaire du cabinet, sans mot de passe.")

    with t4:
        onglet_externes(data)


def onglet_externes(data: dict) -> None:
    """Intervenants extérieurs au cabinet et projets auxquels ils ont accès (en lecture, sans finances)."""
    eq, af, ch = data["equipe"], data["affectations"], data["chantiers"]
    ext = eq[eq["type"] == "Externe"]
    st.markdown("**Intervenants externes**")
    st.caption("Ils sont créés dans « Gérer l'équipe » (appartenance : Intervenant externe). Leur compte de connexion se crée dans Administration "
               "(rôle « Intervenant externe »). Ils ne voient QUE les projets qui leur sont affectés ici, sans aucune donnée financière, client ou contractuelle.")
    if ext.empty:
        st.info("Aucun intervenant externe. Ajoutez-en dans l'onglet « Gérer l'équipe ».")
        return
    noms_projets = ch.set_index("id")["nom"]
    comptes = data["utilisateurs"]
    vue = ext.assign(projets=ext["id"].map(lambda i: ", ".join(af[af["membre_id"] == i]["chantier_id"].map(noms_projets).fillna("?"))),
                     compte=ext["id"].map(lambda i: "Oui" if (comptes["membre_id"] == i).any() else "Non"))
    tableau(vue, id="N°", nom="Nom", organisation="Organisation", poste="Poste", projets="Projets affectés", compte="Compte")
    if not autorise("equipe.affecter"):
        st.caption("Votre rôle ne permet pas de modifier les affectations.")
        return
    if ch.empty:
        st.info("Aucun projet à affecter.")
        return
    st.markdown("**Affecter à un projet**")
    a, b, c = st.columns([1.2, 1.6, 1.2])
    mid = a.selectbox("Intervenant", list(ext["id"]), key=cle("af_membre"),
                      format_func=lambda i: f"{ext.set_index('id').at[i, 'nom']} ({ext.set_index('id').at[i, 'organisation']})")
    cid = b.selectbox("Projet", list(ch["id"]), key=cle("af_projet"), format_func=lambda i: f"{i} | {noms_projets.get(i, '?')}")
    fonction = c.text_input("Fonction sur ce projet", key=cle("af_fonction"), max_chars=80, placeholder="Ex. : Étude de sol")
    if st.button("Affecter", type="primary", key=cle("af_ok")):
        if ((af["membre_id"] == mid) & (af["chantier_id"] == cid)).any():
            st.error("Cet intervenant est déjà affecté à ce projet.")
        else:
            def affecter(d):
                ajouter(d, "affectations", "AF", {"chantier_id": cid, "membre_id": mid, "fonction": espaces(fonction)[:80], "date_debut": date.today()})
                return ["affectations"]
            modifier(affecter, action=f"Intervenant {mid} affecté au projet {cid}", permission="equipe.affecter")
            flash("Affectation enregistrée.")
    mine = af[af["membre_id"].isin(ext["id"])]
    if not mine.empty:
        st.markdown("**Retirer une affectation**")
        mm = mine.set_index("id")
        nm = ext.set_index("id")["nom"]
        aid = st.selectbox("Affectation", list(mm.index), key=cle("af_retrait"),
                           format_func=lambda i: f"{nm.get(mm.at[i, 'membre_id'], '?')} → {noms_projets.get(mm.at[i, 'chantier_id'], '?')} ({mm.at[i, 'fonction'] or 'sans fonction'})")
        if st.checkbox("Confirmer le retrait de l'accès", key=cle("af_conf")) and st.button("Retirer l'accès", key=cle("af_del")):
            modifier(lambda d: (supprimer(d, "affectations", aid), ["affectations"])[1], action=f"Affectation {aid} retirée", permission="equipe.affecter")
            flash("Accès retiré.")


# ---------------------------------------------------------------- CALENDRIER
EVENEMENTS = {"Début de projet": (BLEU, "🏗️"), "Fin prévue": (ROUGE, "🏁"), "Échéance de paiement": (AQUA, "💰"),
              "Tâche": (JAUNE, "✅"), "Relance client": (VIOLET, "📞")}


def evenements_calendrier(data: dict, du: pd.Timestamp, au: pd.Timestamp) -> pd.DataFrame:
    ev = []
    ch = data["chantiers"]
    for _, c in ch.iterrows():
        if du <= c["date_debut"] <= au:
            ev.append((c["date_debut"], "Début de projet", c["nom"], f"Responsable : {c['responsable']}"))
        if du <= c["date_fin_prevue"] <= au and c["avancement"] < 100:
            ev.append((c["date_fin_prevue"], "Fin prévue", c["nom"], f"Avancement {c['avancement']:.0f} %"))
    eo = echeances_ouvertes(data)
    if not eo.empty:
        dv = data["devis"].set_index("id")
        noms = data["clients"].set_index("id")["nom"]
        for _, e in eo[eo["date_echeance"].between(du, au)].iterrows():
            ev.append((e["date_echeance"], "Échéance de paiement", f"{noms.get(dv['client_id'].get(e['devis_id'], ''), '?')} : {e['libelle']}", fcfa(e["restant"])))
    tk = data["taches"]
    for _, t in tk[(tk["statut"] != "Terminé") & tk["date_echeance"].between(du, au)].iterrows():
        ev.append((t["date_echeance"], "Tâche", t["titre"], f"{t['responsable']} · {t['priorite']}"))
    if not data["interactions"].empty:
        noms = data["clients"].set_index("id")["nom"]
        dernier = data["interactions"].sort_values("date").groupby("client_id").tail(1)
        for _, i in dernier[dernier["prochaine_action"].between(du, au)].iterrows():
            ev.append((i["prochaine_action"], "Relance client", noms.get(i["client_id"], "?"), i["note"]))
    out = pd.DataFrame(ev, columns=["date", "type", "titre", "detail"])
    out["date"] = pd.to_datetime(out["date"])
    return out.sort_values("date")


def page_calendrier() -> None:
    data = charger()
    entete_page("Calendrier", "Jalons des projets, échéances, tâches et relances", data)
    auj = pd.Timestamp(date.today())
    mois_liste = list(pd.period_range(auj.to_period("M") - 6, auj.to_period("M") + 12, freq="M"))
    a, b = st.columns([1, 2])
    mois = a.selectbox("Mois", mois_liste, index=6, format_func=nom_mois, key="cal_mois")
    types = b.multiselect("Afficher", list(EVENEMENTS), default=list(EVENEMENTS), key="cal_types")
    ev = evenements_calendrier(data, mois.start_time.normalize(), mois.end_time)
    ev = ev[ev["type"].isin(types)]
    par_jour = {j: g for j, g in ev.groupby(ev["date"].dt.day)}
    st.markdown("""<style>
    .cal { display: grid; grid-template-columns: repeat(7, minmax(0, 1fr)); gap: 6px; }
    .cal-tete { text-align: center; color: #94a3b8; font-size: .75rem; font-weight: 700; text-transform: uppercase; padding: 4px 0; }
    .cal-case { background: #111a2e; border: 1px solid #1f2b45; border-radius: 10px; min-height: 104px; padding: 6px; overflow: hidden; }
    .cal-case.vide { background: transparent; border-color: transparent; }
    .cal-case.auj { border-color: #3b82f6; box-shadow: 0 0 0 1px #3b82f6 inset; }
    .cal-num { font-weight: 700; font-size: .85rem; margin-bottom: 3px; }
    .cal-ev { font-size: .68rem; border-radius: 4px; padding: 2px 5px; margin-bottom: 3px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .cal-plus { font-size: .68rem; color: #94a3b8; }
    </style>""", unsafe_allow_html=True)
    cellules = "".join(f'<div class="cal-tete">{j}</div>' for j in ("Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim"))
    for semaine in calendar.Calendar(firstweekday=0).monthdayscalendar(mois.year, mois.month):
        for jour in semaine:
            if jour == 0:
                cellules += '<div class="cal-case vide"></div>'
                continue
            evs = par_jour.get(jour)
            puces = ""
            if evs is not None:
                for _, e in evs.head(3).iterrows():
                    couleur, icone = EVENEMENTS[e["type"]]
                    puces += (f'<div class="cal-ev" style="background:{couleur}26;border-left:3px solid {couleur}" '
                              f'title="{html.escape(e["type"] + " : " + e["titre"])}">{icone} {html.escape(e["titre"])}</div>')
                if len(evs) > 3:
                    puces += f'<div class="cal-plus">+ {len(evs) - 3} autre(s)</div>'
            est_auj = " auj" if (mois == auj.to_period("M") and jour == auj.day) else ""
            cellules += f'<div class="cal-case{est_auj}"><div class="cal-num">{jour}</div>{puces}</div>'
    st.markdown(f'<div class="cal">{cellules}</div>', unsafe_allow_html=True)
    st.markdown("&nbsp;&nbsp;".join(f'<span class="pastille" style="background:{c}">{i} {n}</span>' for n, (c, i) in EVENEMENTS.items()), unsafe_allow_html=True)
    st.subheader(f"Agenda de {nom_mois(mois).lower()} ({len(ev)} événement(s))")
    tableau(ev, dates=("date",), date="Date", type="Type", titre="Élément", detail="Détail")


# ---------------------------------------------------------------- DOCUMENTS
def dossier_documents() -> Path:
    return DOSSIER_DOCUMENTS / "DEMO" if est_demo() else DOSSIER_DOCUMENTS


def taille_lisible(octets: float) -> str:
    return f"{octets / 1024:.0f} Ko" if octets < 1024 * 1024 else f"{octets / 1024 / 1024:.1f} Mo"


def page_documents() -> None:
    if est_externe():
        page_documents_externe()
        return
    data = charger()
    entete_page("Documents", "Plans, procès-verbaux, contrats et pièces des projets", data)
    doc, ch = data["documents"], data["chantiers"]
    noms_ch = ch.set_index("id")["nom"] if not ch.empty else pd.Series(dtype=str)
    k = st.columns(3)
    with k[0]:
        carte_kpi("📁", BLEU, "Documents", str(len(doc)))
    with k[1]:
        carte_kpi("💾", VIOLET, "Espace utilisé", taille_lisible(doc["taille"].sum()))
    with k[2]:
        carte_kpi("🕒", AQUA, "Ajoutés ce mois", str(int((doc["date"] >= pd.Timestamp(date.today().replace(day=1))).sum())))

    t1, t2 = st.tabs(["Bibliothèque", "Ajouter un document"])
    with t1:
        f1, f2, f3 = st.columns(3)
        q = f1.text_input("Rechercher un titre", key="doc_q")
        cat = f2.multiselect("Catégorie", options_modalites(data, "categorie_doc"), key="doc_cat")
        lien = f3.selectbox("Projet", ["Tous"] + list(noms_ch.index), format_func=lambda i: "Tous" if i == "Tous" else f"{i} | {noms_ch[i]}", key="doc_ch")
        vue = doc
        if q.strip():
            vue = vue[vue["titre"].str.contains(q.strip(), case=False, regex=False)]
        if cat:
            vue = vue[vue["categorie"].isin(cat)]
        if lien != "Tous":
            vue = vue[vue["chantier_id"] == lien]
        vue = vue.assign(lieu=vue["chantier_id"].map(noms_ch).fillna("Cabinet"), poids=vue["taille"].map(taille_lisible), partage=vue["visible_client"].map({"oui": "Oui"}).fillna(""),
                         partage_ext=vue["visible_externe"].map({"oui": "Oui"}).fillna("")).sort_values("date", ascending=False)
        tableau(vue, dates=("date",), id="N°", titre="Document", categorie="Catégorie", lieu="Projet", date="Date", poids="Taille", auteur="Ajouté par", partage="Visible client", partage_ext="Visible intervenants externes")
        if not vue.empty:
            m = vue.set_index("id")
            did = st.selectbox("Ouvrir un document", list(m.index), format_func=lambda i: f"{i} | {m.at[i, 'titre']}", key="doc_sel")
            d = m.loc[did]
            chemin = dossier_documents() / Path(d["fichier"]).name if d["fichier"] else None
            a, b = st.columns([1, 1])
            if chemin and chemin.is_file():
                a.download_button("⬇️ Télécharger", chemin.read_bytes(), Path(d["fichier"]).name, key=f"dl_doc_{did}")
                if chemin.suffix.lower() in (".png", ".jpg", ".jpeg"):
                    st.image(str(chemin), width=420)
            else:
                a.info("Fichier non disponible (exemple de démonstration ou fichier déplacé).")
            if d["chantier_id"]:
                partage = d["visible_client"] == "oui"
                if a.button("🔒 Retirer l'accès client" if partage else "👁️ Partager avec le client", key=cle(f"doc_vis_{did}")):
                    modifier(lambda x: maj(x, "documents", did, {"visible_client": "non" if partage else "oui"}) or ["documents"],
                             action=f"Document {did} {'retiré du portail client' if partage else 'partagé avec le client'}")
                    flash("Accès client retiré." if partage else "Document partagé avec le client du projet.")
                ext_ok = d["visible_externe"] == "oui"
                if a.button("🔒 Retirer l'accès aux externes" if ext_ok else "🤝 Partager avec les intervenants externes du projet", key=cle(f"doc_ext_{did}")):
                    modifier(lambda x: maj(x, "documents", did, {"visible_externe": "non" if ext_ok else "oui"}) or ["documents"],
                             action=f"Document {did} {'retiré aux intervenants externes' if ext_ok else 'partagé avec les intervenants externes'}")
                    flash("Accès retiré aux externes." if ext_ok else "Document partagé avec les intervenants externes affectés au projet.")
            else:
                a.caption("Document général : non partageable avec un client ni un intervenant externe.")
            if b.checkbox("Confirmer la suppression", key=cle(f"doc_c_{did}")) and b.button("🗑️ Supprimer le document", key=cle(f"doc_del_{did}")):
                modifier(lambda x: (supprimer(x, "documents", did), ["documents"])[1], action=f"Document {did} supprimé")
                if chemin:
                    chemin.unlink(missing_ok=True)
                flash("Document supprimé.")

    with t2:
        with st.form(cle("form_doc"), clear_on_submit=False):
            envoi = st.file_uploader("Fichier (PDF, Word, Excel, image, DWG, ZIP ; 25 Mo maximum)", EXTENSIONS_DOC)
            a, b, c = st.columns(3)
            titre = a.text_input("Titre (par défaut : nom du fichier)")
            ch_cat = champ_modalite(b, "Catégorie", "categorie_doc", data, key="doc", form=True)
            lien = c.selectbox("Projet", [""] + list(noms_ch.index), format_func=lambda i: "Général (cabinet)" if i == "" else f"{i} | {noms_ch[i]}")
            visible = st.checkbox("Visible par le client de ce projet (portail client)", help="Seuls les documents d'un projet peuvent être partagés ; le client ne voit que ses propres projets.")
            if st.form_submit_button("Enregistrer le document", type="primary"):
                if envoi is None:
                    st.error("Choisissez un fichier.")
                elif envoi.size > 25 * 1024 * 1024:
                    st.error("Fichier trop volumineux (25 Mo maximum).")
                elif (categorie := valider_modalite(ch_cat)) is None:
                    pass
                else:
                    dossier = dossier_documents()
                    dossier.mkdir(parents=True, exist_ok=True)
                    nid = nouvel_id(data["documents"], "DOC")
                    nom_fichier = f"{nid}_{re.sub(r'[^A-Za-z0-9._-]', '_', Path(envoi.name).stem)[:60]}{Path(envoi.name).suffix.lower()}"
                    try:
                        with open(dossier / nom_fichier, "xb") as f:
                            f.write(envoi.getvalue())
                    except OSError as e:
                        st.error(f"Enregistrement impossible : {e}")
                        st.stop()
                    modifier(lambda d: ajouter(d, "documents", "DOC", {"chantier_id": lien, "titre": titre.strip() or envoi.name, "categorie": categorie,
                                                                     "date": date.today(), "fichier": nom_fichier, "taille": envoi.size,
                                                                     "auteur": utilisateur_courant()["nom"], "visible_client": "oui" if (visible and lien) else "non"}) and ["documents"],
                             action=f"Document ajouté : {titre.strip() or envoi.name}")
                    flash("Document enregistré.")
        st.caption(f"Les fichiers sont rangés dans le dossier « {DOSSIER_DOCUMENTS.name} » à côté de l'application" + (" (sous-dossier DEMO en démonstration)." if est_demo() else "."))


# =============================================================================
# 12 sexies. SUIVI TECHNIQUE, FINANCIER ET ADMINISTRATIF D'UN CHANTIER
# =============================================================================
def prevision_fin(c, delai_avenants: float = 0.0) -> dict:
    """Date de livraison réellement attendue, d'après le rythme constaté, comparée à l'échéance contractuelle."""
    auj = pd.Timestamp(date.today())
    contractuelle = c["date_fin_prevue"] + pd.Timedelta(days=int(delai_avenants))
    if c["avancement"] >= 100:
        reelle = c["date_fin_reelle"] if pd.notna(c["date_fin_reelle"]) else auj
        return {"estimee": reelle, "contractuelle": contractuelle, "ecart": (reelle - contractuelle).days, "fiable": True, "terminee": True}
    ecoule = (auj - c["date_debut"]).days
    if c["avancement"] <= 0 or ecoule < 14:
        return {"estimee": contractuelle, "contractuelle": contractuelle, "ecart": 0, "fiable": False, "terminee": False}
    estimee = auj + pd.Timedelta(days=round((100 - c["avancement"]) * ecoule / c["avancement"]))
    return {"estimee": estimee, "contractuelle": contractuelle, "ecart": (estimee - contractuelle).days, "fiable": True, "terminee": False}


def delai_avenants_signes(data: dict, cid: str) -> tuple[float, float]:
    av = data["avenants"]
    av = av[(av["chantier_id"] == cid) & (av["statut"] == "Signé")]
    return float(av["montant"].sum()), float(av["delai_jours"].sum())


def etat_jalon(j) -> str:
    if pd.notna(j["date_reelle"]):
        return "Atteint"
    return "En retard" if pd.notna(j["date_prevue"]) and j["date_prevue"] < pd.Timestamp(date.today()) else "À venir"


def niveau_risque(score: float) -> str:
    return "Critique" if score >= 15 else ("Élevé" if score >= 8 else "Modéré")


def _vide(v) -> bool:
    return v is None or (not isinstance(v, (str, list, tuple)) and bool(pd.isna(v)))


def champ_generique(conteneur, f: dict, courant, key: str):
    """Affiche le champ adapté à son type (texte, zone de texte, date, nombre, entier, liste) et renvoie la valeur saisie."""
    k, lab = f["kind"], f["label"] + (" *" if f.get("requis") else "")
    if k == "text":
        return conteneur.text_input(lab, "" if _vide(courant) else str(courant), key=key, max_chars=f.get("max", 120), placeholder=f.get("aide", ""))
    if k == "area":
        return conteneur.text_area(lab, "" if _vide(courant) else str(courant), key=key, max_chars=f.get("max", 1000), height=90)
    if k == "date":
        v = None if _vide(courant) else pd.Timestamp(courant).date()
        if v is None and f.get("aujourdhui"):
            v = date.today()
        return conteneur.date_input(lab, value=v, format="DD/MM/YYYY", key=key)
    if k == "num":
        v = float(f.get("defaut", 0.0) if _vide(courant) else courant)
        return conteneur.number_input(lab, min_value=float(f.get("min", 0.0)), max_value=float(f["max"]) if "max" in f else None,
                                      value=v, step=float(f.get("step", 1000.0)), key=key)
    if k == "int":
        v = int(f.get("defaut", min(max(0, f.get("min", 0)), f.get("max", 100000))) if _vide(courant) else courant)
        return conteneur.number_input(lab, min_value=int(f.get("min", 0)), max_value=int(f.get("max", 100000)), value=v, step=1, key=key)
    opts = list(f["options"])
    if not _vide(courant) and courant not in opts:
        opts.append(courant)
    return conteneur.selectbox(lab, opts, index=opts.index(courant) if not _vide(courant) and courant in opts else 0, key=key)


def controler_champs(champs: list, vals: dict) -> tuple[dict, str]:
    """Contrôle chaque champ selon son type : texte lisible, date plausible, nombre dans ses bornes, choix de la liste."""
    propre = {}
    for f in champs:
        col, v, lab = f["col"], vals[f["col"]], f["label"]
        if f["kind"] == "text":
            v = espaces(nettoyer_saisie(v, 500))
            if f.get("requis") and not v:
                return propre, f"« {lab} » est obligatoire."
            if v and (len(v) > f.get("max", 120) or sum(c.isalnum() for c in v) < 2):
                return propre, f"« {lab} » doit contenir un texte lisible ({f.get('max', 120)} caractères maximum)."
        elif f["kind"] == "area":
            v, e = verifier_texte_libre(v, f"« {lab} »", f.get("max", 1000))
            if e:
                return propre, e
            if f.get("requis") and not v:
                return propre, f"« {lab} » est obligatoire."
        elif f["kind"] == "date":
            if v is None:
                if f.get("requis"):
                    return propre, f"« {lab} » est obligatoire."
            elif not (2000 <= v.year <= 2100):
                return propre, f"« {lab} » : date invalide."
        elif f["kind"] in ("num", "int"):
            v = float(v)
            if f.get("positif") and v <= 0:
                return propre, f"« {lab} » doit être supérieur à zéro."
        elif f["kind"] == "select" and v not in f["options"] and not f.get("libre"):
            return propre, f"« {lab} » : choix invalide."
        propre[col] = v
    return propre, ""


def crud_chantier(data: dict, table: str, cid: str, *, titre: str, champs: list, colonnes: list, libelle: str, prefixe: str,
                  tri: tuple = ("date", False), defauts: dict | None = None, auto=None, auto_ajout=None, calc=None, valider=None,
                  montants=(), dates=(), pourcents=()) -> None:
    """Liste + ajout + modification + suppression d'une rubrique du chantier, avec contrôle de chaque champ."""
    droit = ecriture_autorisee([table])
    vue = data[table][data[table]["chantier_id"] == cid]
    if calc:
        vue = calc(vue)
    if vue.empty:
        st.info(f"Aucun enregistrement dans « {titre} » pour ce projet.")
    else:
        tableau(vue.sort_values(tri[0], ascending=tri[1]), montants=montants, dates=dates, pourcents=pourcents, **dict(colonnes))
    if not droit:
        st.caption("Votre rôle consulte cette rubrique sans pouvoir la modifier.")
        return

    def finaliser(propre: dict, ident: str):
        err = valider(propre, ident) if valider else ""
        return ({**propre, **(auto(propre) if auto else {})}, err)

    def mise_en_page(valeurs_courantes: dict, suffixe: str) -> dict:
        saisies, cols = {}, st.columns(2)
        for i, f in enumerate(champs):
            cible = st if f["kind"] == "area" else cols[i % 2]
            saisies[f["col"]] = champ_generique(cible, f, valeurs_courantes.get(f["col"]), cle(f"{table}_{f['col']}_{suffixe}"))
        return saisies

    with st.expander(f"➕ Ajouter : {titre.lower()}", expanded=vue.empty):
        with st.form(cle(f"add_{table}_{cid}")):
            saisies = mise_en_page(defauts or {}, f"new_{cid}")
            if st.form_submit_button("Enregistrer", type="primary"):
                propre, err = controler_champs(champs, saisies)
                if not err:
                    propre, err = finaliser(propre, "")
                if err:
                    st.error(err)
                else:
                    modifier(lambda d: ajouter(d, table, prefixe, {"chantier_id": cid, **propre, **(auto_ajout(propre) if auto_ajout else {})}) and [table], action=f"{titre} : ajout sur {cid}")
                    flash("Enregistré.")
    if vue.empty:
        return
    with st.expander(f"✏️ Modifier ou supprimer : {titre.lower()}"):
        m = vue.set_index("id")
        ident = st.selectbox("Élément", list(m.index), format_func=lambda i: f"{i} | {m.at[i, libelle]}", key=cle(f"sel_{table}_{cid}"))
        ligne = m.loc[ident].to_dict()
        saisies = mise_en_page(ligne, ident)
        x, y = st.columns(2)
        if x.button("Enregistrer les modifications", type="primary", key=cle(f"save_{table}_{ident}")):
            propre, err = controler_champs(champs, saisies)
            if not err:
                propre, err = finaliser(propre, ident)
            if err:
                st.error(err)
            else:
                modifier(lambda d: (maj(d, table, ident, propre), [table])[1], action=f"{titre} : {ident} modifié")
                flash("Modifications enregistrées.")
        if y.checkbox("Confirmer la suppression", key=cle(f"conf_{table}_{ident}")) and y.button("🗑️ Supprimer", key=cle(f"del_{table}_{ident}")):
            modifier(lambda d: (supprimer(d, table, ident), [table])[1], action=f"{titre} : {ident} supprimé")
            flash("Supprimé.")


def historique_chantier(data: dict, cid: str) -> pd.DataFrame:
    """Chronologie unique : technique, financier et administratif."""
    ev = []
    g = lambda t: data[t][data[t]["chantier_id"] == cid]
    for _, r in g("journal_chantier").iterrows():
        ev.append((r["date"], "Technique", f"Journal : {r['travaux'][:90]}"))
    for _, r in g("phases").iterrows():
        if pd.notna(r["date_fin_reelle"]):
            ev.append((r["date_fin_reelle"], "Technique", f"Phase terminée : {r['phase']}"))
    for _, r in g("jalons").iterrows():
        if pd.notna(r["date_reelle"]):
            ev.append((r["date_reelle"], "Technique", f"Jalon atteint : {r['libelle']}"))
    for _, r in g("risques").iterrows():
        ev.append((r["date"], "Technique", f"Risque {r['statut'].lower()} : {r['description'][:80]}"))
    for _, r in g("photos").iterrows():
        ev.append((r["date"], "Technique", f"Photo : {r['legende'] or r['fichier']}"))
    for _, r in g("situations").iterrows():
        ev.append((r["date"], "Financier", f"Situation n°{r['numero']:.0f} ({r['statut'].lower()}) : {fcfa(r['montant_travaux'])}"))
    for _, r in g("depenses").iterrows():
        ev.append((r["date"], "Financier", f"Dépense {r['categorie'].lower()} : {fcfa(r['montant'])}"))
    for _, r in g("avenants").iterrows():
        ev.append((r["date"], "Administratif", f"Avenant n°{r['numero']:.0f} ({r['statut'].lower()}) : {r['objet']}"))
    for _, r in g("ordres_service").iterrows():
        ev.append((r["date"], "Administratif", f"Ordre de service {r['numero']} : {r['objet']}"))
    for _, r in g("receptions").iterrows():
        quand = r["date_reelle"] if pd.notna(r["date_reelle"]) else r["date_prevue"]
        ev.append((quand, "Administratif", f"{r['type']} : {r['statut'].lower()}"))
    out = pd.DataFrame(ev, columns=["date", "domaine", "evenement"])
    out["date"] = pd.to_datetime(out["date"])
    return out.sort_values("date", ascending=False).reset_index(drop=True)


def gantt_phases(ph: pd.DataFrame) -> None:
    ph = ph[ph["date_debut"].notna() & ph["date_fin_prevue"].notna()].sort_values("ordre")
    if ph.empty:
        return
    couleurs = {"À venir": GRIS, "En cours": BLEU, "Terminée": AQUA}
    duree = (ph["date_fin_prevue"] - ph["date_debut"]).dt.total_seconds() * 1000
    teintes = [couleurs.get(s, GRIS) for s in ph["statut"]]
    fig = go.Figure()
    fig.add_bar(y=ph["phase"], x=duree, base=ph["date_debut"], orientation="h", marker=dict(color=teintes, opacity=.3), name="Prévu",
                hovertemplate="%{y}<extra>Prévu</extra>")
    fig.add_bar(y=ph["phase"], x=duree * ph["avancement"].values / 100, base=ph["date_debut"], orientation="h", width=.38, marker=dict(color=teintes),
                name="Réalisé", text=[f"{a:.0f} %" for a in ph["avancement"]], textposition="inside", hovertemplate="%{y} : %{text}<extra>Réalisé</extra>")
    auj = pd.Timestamp(date.today())
    fig.add_shape(type="line", x0=auj, x1=auj, y0=0, y1=1, yref="paper", line=dict(color="#f8fafc", dash="dot", width=1.5))
    fig.update_layout(barmode="overlay")
    fig.update_yaxes(autorange="reversed")
    fig.update_xaxes(type="date")
    graphique(fig, "Phases du projet (barre pleine = avancement réel)", 110 + 34 * len(ph))


def fiche_chantier_pdf(data: dict, cid: str) -> bytes:
    """Fiche de suivi complète : identité, indicateurs, phases, jalons, finances, avenants, risques, ordres de service, réception."""
    ch = suivi_chantiers(data)
    c = ch[ch["id"] == cid].iloc[0]
    dv = data["devis"].set_index("id")
    prix = float(dv["prix_ht"].get(c["devis_id"], 0))
    montant_av, delai_av = delai_avenants_signes(data, cid)
    pf = prevision_fin(c, delai_av)
    g = lambda t: data[t][data[t]["chantier_id"] == cid]
    d = lambda x: f"{x:%d/%m/%Y}" if pd.notna(x) else "-"
    pdf = RapportPDF(f"Fiche de suivi {cid}")
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 9, lat(f"Fiche de suivi - {c['nom']}"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 5, lat(f"{cid}  |  {c['localisation'] or '-'}  |  Responsable : {c['responsable'] or '-'}  |  Edite le {date.today():%d/%m/%Y}"), new_x="LMARGIN", new_y="NEXT")
    pdf.titre_section("Indicateurs")
    pdf.cartes([("Avancement reel", f"{c['avancement']:.0f} %"), ("Avancement attendu", f"{c['theorique']:.0f} %"), ("Etat", c["etat"]),
                ("Contrat HT revise", fcfa(prix + montant_av)), ("Depenses", fcfa(c["depenses"])),
                ("Fin estimee", d(pf["estimee"]) if pf["fiable"] else "non estimable"),
                ("Debut", d(c["date_debut"])), ("Fin contractuelle", d(pf["contractuelle"])), ("Ecart de delai", f"{pf['ecart']:+d} j" if pf["fiable"] else "-")])
    ph = g("phases").sort_values("ordre")
    pdf.titre_section("Phases")
    pdf.table(["Phase", "Debut", "Fin prevue", "Fin reelle", "Avancement", "Statut"],
              [[r["phase"], d(r["date_debut"]), d(r["date_fin_prevue"]), d(r["date_fin_reelle"]), f"{r['avancement']:.0f} %", r["statut"]] for _, r in ph.iterrows()],
              [50, 25, 28, 28, 25, 34], "LLLLRL")
    jl = g("jalons").sort_values("date_prevue")
    pdf.titre_section("Jalons")
    pdf.table(["Jalon", "Prevu le", "Atteint le", "Etat"], [[r["libelle"], d(r["date_prevue"]), d(r["date_reelle"]), etat_jalon(r)] for _, r in jl.iterrows()],
              [90, 30, 30, 40], "LLLL")
    st_ = g("situations").sort_values("numero")
    pdf.titre_section("Situations de travaux")
    pdf.table(["N°", "Date", "Libelle", "Executes", "Valides", "Statut"],
              [[f"{r['numero']:.0f}", d(r["date"]), r["libelle"], fcfa(r["montant_travaux"]), fcfa(r["montant_valide"]), r["statut"]] for _, r in st_.iterrows()],
              [12, 24, 52, 36, 36, 30], "LLLRRL")
    av = g("avenants").sort_values("numero")
    pdf.titre_section("Avenants")
    pdf.table(["N°", "Date", "Objet", "Montant", "Delai (j)", "Statut"],
              [[f"{r['numero']:.0f}", d(r["date"]), r["objet"], fcfa(r["montant"]), f"{r['delai_jours']:+.0f}", r["statut"]] for _, r in av.iterrows()],
              [12, 24, 62, 36, 22, 34], "LLLRRL")
    os_ = g("ordres_service").sort_values("date")
    pdf.titre_section("Ordres de service")
    pdf.table(["N°", "Date", "Objet", "Emis par", "Statut"], [[r["numero"], d(r["date"]), r["objet"], r["emis_par"], r["statut"]] for _, r in os_.iterrows()],
              [22, 24, 80, 38, 26], "LLLLL")
    rk = g("risques").assign(score=lambda x: x["probabilite"] * x["impact"]).sort_values("score", ascending=False)
    pdf.titre_section("Risques")
    pdf.table(["Risque", "Categorie", "Score", "Niveau", "Statut"],
              [[r["description"], r["categorie"], f"{r['score']:.0f}", niveau_risque(r["score"]), r["statut"]] for _, r in rk.iterrows()],
              [78, 34, 18, 28, 32], "LLRLL")
    rc = g("receptions").sort_values("date_prevue")
    pdf.titre_section("Reception")
    pdf.table(["Type", "Prevue le", "Realisee le", "Statut"], [[r["type"], d(r["date_prevue"]), d(r["date_reelle"]), r["statut"]] for _, r in rc.iterrows()],
              [50, 30, 30, 80], "LLLL")
    jr = g("journal_chantier").sort_values("date", ascending=False).head(10)
    pdf.titre_section("Journal de chantier (10 dernieres entrees)")
    pdf.table(["Date", "Meteo", "Effectif", "Travaux"], [[d(r["date"]), r["meteo"], f"{r['effectif']:.0f}", r["travaux"]] for _, r in jr.iterrows()],
              [24, 26, 20, 120], "LLRL")
    return bytes(pdf.output())


def rapport_projet_pdf(data: dict, cid: str, jusqu_au: date) -> bytes:
    """Rapport complet d'un projet depuis son commencement jusqu'à la date choisie (réservé au personnel autorisé)."""
    exiger("projet.rapport")
    ch = data["chantiers"]
    ch = ch[ch["id"] == cid]
    if ch.empty:
        raise ValueError("Projet introuvable.")
    c = ch.iloc[0]
    fin = pd.Timestamp(jusqu_au)
    if fin < c["date_debut"]:
        raise ValueError("La date du rapport est antérieure au début du projet.")
    d = lambda x: f"{x:%d/%m/%Y}" if pd.notna(x) else "-"
    g = lambda t, col="date": data[t][(data[t]["chantier_id"] == cid) & (data[t][col].isna() | (data[t][col] <= fin))] if col else data[t][data[t]["chantier_id"] == cid]
    devis = data["devis"][data["devis"]["id"] == c["devis_id"]]
    dv = devis.iloc[0] if len(devis) else None
    client = data["clients"][data["clients"]["id"] == dv["client_id"]] if dv is not None else data["clients"].iloc[0:0]
    nature = c["nature"] or "Travaux"
    pdf = RapportPDF(f"Rapport de projet {cid}")
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 9, lat(f"Rapport de projet - {c['nom']}"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(0, 5, lat(f"{cid}  |  {nature}  |  Du {d(c['date_debut'])} au {d(fin)}  |  Edite le {date.today():%d/%m/%Y}"), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "I", 8)
    pdf.cell(0, 5, lat(f"Etat du projet arrete au {d(fin)} : les evenements posterieurs a cette date ne figurent pas dans ce rapport."), new_x="LMARGIN", new_y="NEXT")

    pdf.titre_section("1. Identification")
    pdf.table(["Rubrique", "Valeur"], [
        ["Projet", f"{c['nom']} ({cid})"], ["Nature", "Etudes" if nature == "Études" else "Travaux"],
        ["Client", client.iloc[0]["nom"] if len(client) else "-"], ["Localisation", c["localisation"] or "-"],
        ["Responsable", c["responsable"] or "-"], ["Debut", d(c["date_debut"])], ["Fin prevue (planning)", d(c["date_fin_prevue"])],
        ["Fin reelle", d(c["date_fin_reelle"]) if pd.notna(c["date_fin_reelle"]) and c["date_fin_reelle"] <= fin else "-"]], [50, 140], "LL")

    av_hist = data["avancements"][(data["avancements"]["chantier_id"] == cid) & (data["avancements"]["date"] <= fin)].sort_values("date")
    avancement = float(av_hist.iloc[-1]["avancement"]) if len(av_hist) else 0.0
    duree = max((c["date_fin_prevue"] - c["date_debut"]).days, 1)
    theorique = min(max((fin - c["date_debut"]).days / duree * 100, 0), 100)
    contrats_av = data["avenants"][(data["avenants"]["chantier_id"] == cid) & (data["avenants"]["statut"] == "Signé") & (data["avenants"]["date"] <= fin)]
    paiements = data["paiements"][(data["paiements"]["devis_id"] == c["devis_id"]) & (data["paiements"]["date_paiement"] <= fin)]
    factures = data["factures"][(data["factures"]["devis_id"] == c["devis_id"]) & (data["factures"]["statut"] != "Annulée") & (data["factures"]["date_emission"] <= fin)]
    dep = data["depenses"][(data["depenses"]["chantier_id"] == cid) & (data["depenses"]["statut"] != "Annulée") & (data["depenses"]["date"] <= fin)]
    prix_ht = float(dv["prix_ht"]) if dv is not None else 0.0
    encaisse, charges = float(paiements["montant"].sum()), float(dep["montant"].sum())
    pdf.titre_section("2. Indicateurs a la date du rapport")
    pdf.cartes([("Avancement reel", f"{avancement:.0f} %"), ("Avancement attendu", f"{theorique:.0f} %"), ("Ecart", f"{avancement - theorique:+.0f} pts"),
                ("Contrat HT revise", fcfa(prix_ht + float(contrats_av["montant"].sum()))), ("Encaisse", fcfa(encaisse)), ("Depenses", fcfa(charges))])

    pdf.titre_section("3. Contrat, honoraires et conditions de paiement")
    if dv is not None:
        pdf.table(["Rubrique", "Valeur"], [
            ["Devis", f"{dv['id']} du {d(dv['date_devis'])} ({dv['statut'] if dv['statut'] != 'Validé' or pd.isna(dv['date_decision']) or dv['date_decision'] <= fin else 'En attente'})"], ["Objet", dv["objet"]],
            ["Prix HT", fcfa(dv["prix_ht"])], ["TVA", f"{dv['tva_pct']:g} %" if dv["tva_pct"] > 0 else "Non assujetti"], ["Prix TTC / net", fcfa(dv["prix_ttc"])],
            ["Conditions de paiement", (dv["conditions_paiement"] or "-") if pd.isna(dv["conditions_date"]) or dv["conditions_date"] <= fin else "-"],
            ["Accord conclu le", d(dv["conditions_date"]) if pd.notna(dv["conditions_date"]) and dv["conditions_date"] <= fin else "-"]], [50, 140], "LL")
        hn = honoraires_devis(data, dv["id"])
        if len(hn):
            pdf.ln(2)
            pdf.table(["Prestation", "Precision", "Montant (cout)", "Debours"],
                      [[r["prestation"], r["libelle"], fcfa(r["montant"]), "Oui" if r["debours"] == "oui" else "Non"] for _, r in hn.iterrows()], [70, 55, 40, 25], "LLRL")
    av = data["avenants"][(data["avenants"]["chantier_id"] == cid) & (data["avenants"]["date"] <= fin)].sort_values("numero")
    pdf.titre_section("4. Avenants")
    pdf.table(["N°", "Date", "Objet", "Montant", "Delai (j)"],
              [[f"{r['numero']:.0f}", d(r["date"]), r["objet"], fcfa(r["montant"]), f"{r['delai_jours']:+.0f}"] for _, r in av.iterrows()], [14, 26, 84, 40, 26], "LLLRR")

    pdf.titre_section("5. Avancement : historique")
    pdf.table(["Date", "Avancement"], [[d(r["date"]), f"{r['avancement']:.0f} %"] for _, r in av_hist.iterrows()], [40, 40], "LR")
    ph = data["phases"][(data["phases"]["chantier_id"] == cid) & (data["phases"]["date_debut"] <= fin)].sort_values("ordre")
    pdf.titre_section("6. Phases demarrees a la date du rapport")
    fini = lambda r: pd.notna(r["date_fin_reelle"]) and r["date_fin_reelle"] <= fin
    pdf.table(["Phase", "Debut", "Fin prevue", "Fin reelle", "Etat a la date"],
              [[r["phase"], d(r["date_debut"]), d(r["date_fin_prevue"]), d(r["date_fin_reelle"]) if fini(r) else "-",
                "Terminee" if fini(r) else "En cours"] for _, r in ph.iterrows()], [60, 28, 30, 30, 42], "LLLLL")
    jl = data["jalons"][(data["jalons"]["chantier_id"] == cid) & (data["jalons"]["date_prevue"] <= fin)].sort_values("date_prevue")
    pdf.titre_section("7. Jalons prevus jusqu'a la date")
    pdf.table(["Jalon", "Prevu le", "Atteint le", "Etat"],
              [[r["libelle"], d(r["date_prevue"]), d(r["date_reelle"]) if pd.notna(r["date_reelle"]) and r["date_reelle"] <= fin else "-",
                "Atteint" if pd.notna(r["date_reelle"]) and r["date_reelle"] <= fin else "En retard"] for _, r in jl.iterrows()], [90, 30, 30, 40], "LLLL")

    pdf.titre_section("8. Finances a la date du rapport")
    ech = data["echeances"][(data["echeances"]["devis_id"] == c["devis_id"]) & (data["echeances"]["date_echeance"] <= fin)].sort_values("date_echeance")
    pdf.table(["Echeance (echue a la date)", "Prevue le", "Montant"], [[r["libelle"], d(r["date_echeance"]), fcfa(r["montant"])] for _, r in ech.iterrows()], [80, 40, 50], "LLR")
    pdf.ln(2)
    pdf.table(["Facture", "Type", "Emise le", "Montant TTC"], [[r["numero"], r["type"], d(r["date_emission"]), fcfa(r["montant_ttc"])] for _, r in factures.sort_values("date_emission").iterrows()], [40, 50, 30, 50], "LLLR")
    pdf.ln(2)
    pdf.table(["Paiement recu", "Mode", "Reference", "Montant"], [[d(r["date_paiement"]), r["mode"], r["reference"], fcfa(r["montant"])] for _, r in paiements.sort_values("date_paiement").iterrows()], [30, 40, 60, 40], "LLLR")
    if len(dep):
        pdf.ln(2)
        par_cat = dep.groupby("categorie")["montant"].sum().sort_values(ascending=False)
        pdf.table(["Depenses par categorie", "Montant"], [[k, fcfa(v)] for k, v in par_cat.items()], [100, 50], "LR")
    pdf.ln(2)
    pdf.table(["Synthese", "Montant"], [["Encaisse", fcfa(encaisse)], ["Facture (TTC)", fcfa(factures["montant_ttc"].sum())],
                                         ["Depenses constatees", fcfa(charges)], ["Resultat de tresorerie a la date", fcfa(encaisse - charges)]], [100, 50], "LR")
    sit = data["situations"][(data["situations"]["chantier_id"] == cid) & (data["situations"]["date"] <= fin)].sort_values("numero")
    if nature != "Études":
        pdf.titre_section("9. Situations de travaux")
        pdf.table(["N°", "Date", "Libelle", "Executes", "Valides"],
                  [[f"{r['numero']:.0f}", d(r["date"]), r["libelle"], fcfa(r["montant_travaux"]), fcfa(r["montant_valide"])] for _, r in sit.iterrows()], [14, 26, 62, 44, 44], "LLLRR")
    cmd = data["commandes"][(data["commandes"]["chantier_id"] == cid) & (data["commandes"]["date"] <= fin) & (data["commandes"]["statut"] != "Annulée")]
    lg = data["lignes_commande"]
    tot_cmd = {i: float((lg[lg["commande_id"] == i]["quantite"] * lg[lg["commande_id"] == i]["prix_unitaire"]).sum()) for i in cmd["id"]}
    fr = data["fournisseurs"].set_index("id")["nom"]
    pdf.titre_section("10. Achats")
    pdf.table(["N°", "Date", "Fournisseur", "Montant"], [[r["numero"], d(r["date"]), fr.get(r["fournisseur_id"], "?"), fcfa(tot_cmd[r["id"]])] for _, r in cmd.iterrows()], [30, 30, 80, 50], "LLLR")

    os_ = data["ordres_service"][(data["ordres_service"]["chantier_id"] == cid) & (data["ordres_service"]["date"] <= fin)].sort_values("date")
    pdf.titre_section("11. Ordres de service")
    pdf.table(["N°", "Date", "Objet", "Emis par"], [[r["numero"], d(r["date"]), r["objet"], r["emis_par"]] for _, r in os_.iterrows()], [24, 26, 100, 40], "LLLL")
    rk = data["risques"][(data["risques"]["chantier_id"] == cid) & (data["risques"]["date"] <= fin)]
    rk = rk.assign(score=rk["probabilite"] * rk["impact"]).sort_values("score", ascending=False)
    pdf.titre_section("12. Risques identifies")
    pdf.table(["Risque", "Identifie le", "Categorie", "Score", "Niveau"], [[r["description"], d(r["date"]), r["categorie"], f"{r['score']:.0f}", niveau_risque(r["score"])] for _, r in rk.iterrows()], [70, 26, 34, 18, 42], "LLLRL")
    rc = data["receptions"][(data["receptions"]["chantier_id"] == cid) & (data["receptions"]["date_prevue"] <= fin)].sort_values("date_prevue")
    pdf.titre_section("13. Reception")
    pdf.table(["Type", "Prevue le", "Realisee le", "Etat a la date"], [[r["type"], d(r["date_prevue"]), d(r["date_reelle"]) if pd.notna(r["date_reelle"]) and r["date_reelle"] <= fin else "-",
                                                                           "Realisee" if pd.notna(r["date_reelle"]) and r["date_reelle"] <= fin else "Non realisee"] for _, r in rc.iterrows()], [60, 34, 34, 62], "LLLL")
    jr = data["journal_chantier"][(data["journal_chantier"]["chantier_id"] == cid) & (data["journal_chantier"]["date"] <= fin)].sort_values("date")
    pdf.titre_section("14. Journal de chantier")
    pdf.table(["Date", "Meteo", "Effectif", "Travaux"], [[d(r["date"]), r["meteo"], f"{r['effectif']:.0f}", r["travaux"]] for _, r in jr.iterrows()], [24, 26, 20, 120], "LLRL")

    eq = data["equipe"].set_index("id")
    af = data["affectations"][(data["affectations"]["chantier_id"] == cid) & (data["affectations"]["date_debut"].isna() | (data["affectations"]["date_debut"] <= fin))]
    pdf.titre_section("15. Equipe et intervenants")
    lignes_eq = [["Responsable", c["responsable"] or "-", "Cabinet", ""]]
    for _, r in af.iterrows():
        m = eq.loc[r["membre_id"]] if r["membre_id"] in eq.index else None
        lignes_eq.append([r["fonction"] or "Intervenant", m["nom"] if m is not None else "?", (m["organisation"] or "Externe") if m is not None and m["type"] == "Externe" else "Cabinet", d(r["date_debut"])])
    pdf.table(["Fonction", "Nom", "Organisation", "Depuis le"], lignes_eq, [45, 55, 60, 30], "LLLL")
    tk = data["taches"][(data["taches"]["chantier_id"] == cid) & (data["taches"]["date_creation"].isna() | (data["taches"]["date_creation"] <= fin))].sort_values("date_echeance")
    pdf.titre_section("16. Taches")
    pdf.table(["Tache", "Responsable", "Creee le", "Echeance"], [[r["titre"], r["responsable"], d(r["date_creation"]), d(r["date_echeance"])] for _, r in tk.iterrows()], [80, 45, 32, 33], "LLLL")
    doc = data["documents"][(data["documents"]["chantier_id"] == cid) & (data["documents"]["date"] <= fin)].sort_values("date")
    pdf.titre_section("17. Documents du projet")
    pdf.table(["Date", "Titre", "Categorie"], [[d(r["date"]), r["titre"], r["categorie"]] for _, r in doc.iterrows()], [28, 110, 52], "LLL")
    return bytes(pdf.output())


PHASES_TYPE = ["Installation de chantier", "Terrassement", "Fondations", "Élévation", "Toiture", "Second œuvre", "Finitions",
               "Aménagements extérieurs", "Réception"]


def page_fiche_chantier() -> None:
    if est_externe():
        page_fiche_projet_externe()
        return
    data = charger()
    entete_page("Fiche projet", "Suivi des études et des chantiers : technique, financier et administratif", data)
    ch = suivi_chantiers(data)
    if ch.empty:
        st.info("Un projet est créé automatiquement quand un devis est validé.")
        return
    noms = ch.set_index("id")["nom"]
    cid = st.selectbox("Projet", list(noms.index), format_func=lambda i: f"{i} | {noms[i]}", key="fiche_ch")
    c = ch[ch["id"] == cid].iloc[0]
    dv = data["devis"].set_index("id")
    prix_ht = float(dv["prix_ht"].get(c["devis_id"], 0))
    cout_prevu = float(dv["cout_revient"].get(c["devis_id"], 0))
    montant_av, delai_av = delai_avenants_signes(data, cid)
    pf = prevision_fin(c, delai_av)
    g = lambda t: data[t][data[t]["chantier_id"] == cid]
    sit = g("situations")
    valide = float(sit[sit["statut"].isin(["Validée", "Payée"])]["montant_valide"].sum())
    contrat = prix_ht + montant_av
    auj = pd.Timestamp(date.today())

    x, y = st.columns([4, 1.3], vertical_alignment="bottom")
    x.caption(f"{'Études' if c['nature'] == 'Études' else 'Chantier'} · {c['localisation'] or 'Lieu non renseigné'} · Responsable : {c['responsable'] or '-'} · Début {c['date_debut']:%d/%m/%Y} · Fin contractuelle {pf['contractuelle']:%d/%m/%Y}")
    y.download_button("📄 Fiche de suivi (PDF)", fiche_chantier_pdf(data, cid), f"fiche_{cid}.pdf", "application/pdf", key=f"dl_fiche_{cid}", **PLEINE_LARGEUR)

    if autorise("projet.rapport"):
        with st.expander("📑 Rapport complet du projet (du début à une date choisie)"):
            r1, r2 = st.columns([1, 2], vertical_alignment="bottom")
            jusqu = r1.date_input("Rapport arrêté au", max(date.today(), c["date_debut"].date()),
                                  min_value=c["date_debut"].date(), max_value=max(date.today(), c["date_debut"].date()), key=cle(f"rap_date_{cid}"), format="DD/MM/YYYY")
            try:
                r2.download_button("Télécharger le rapport (PDF)", rapport_projet_pdf(data, cid, jusqu), f"rapport_{cid}_{jusqu:%Y%m%d}.pdf", "application/pdf",
                                   key=cle(f"rap_dl_{cid}"), type="primary")
            except ValueError as e:
                r2.error(str(e))
    phases_dispo = PHASES_ETUDE if c["nature"] == "Études" else PHASES_TYPE
    tabs = st.tabs(["Synthèse", "Phases", "Jalons", "Journal", "Situations", "Ordres de service", "Avenants", "Risques", "Photos datées", "Réception"])

    with tabs[0]:
        libelle_etat, couleur_etat = COULEURS_ETAT[c["etat"]]
        k = st.columns(4)
        with k[0]:
            carte_kpi("🏗️", couleur_etat, "Avancement réel", f"{c['avancement']:.0f} %", f'<span class="kpi-sous">attendu {c["theorique"]:.0f} % · {libelle_etat}</span>')
        with k[1]:
            if pf["fiable"]:
                texte = f'<span style="color:{ROUGE if pf["ecart"] > 0 else AQUA};font-weight:700">{pf["ecart"]:+d} j</span> <span class="kpi-sous">vs contrat ({pf["contractuelle"]:%d/%m/%Y})</span>'
            else:
                texte = '<span class="kpi-sous">estimable après 14 jours de travaux</span>'
            carte_kpi("🏁", BLEU, "Fin estimée" if not pf["terminee"] else "Fin réelle", f"{pf['estimee']:%d/%m/%Y}" if pf["fiable"] else "-", texte)
        with k[2]:
            carte_kpi("📑", VIOLET, "Contrat révisé (HT)", court(contrat), f'<span class="kpi-sous">avenants signés : {court(montant_av)}</span>', None, DEVISE)
        with k[3]:
            bcx = budgets_chantiers(data).set_index("id")
            budget_rev = float(bcx.at[cid, "budget_revise"]) if cid in bcx.index else cout_prevu
            payees_c, engagees_c = (float(bcx.at[cid, "payees"]), float(bcx.at[cid, "engagees"])) if cid in bcx.index else (0.0, 0.0)
            conso = c["depenses"] / budget_rev * 100 if budget_rev else 0
            carte_kpi("💸", JAUNE if conso <= c["avancement"] + 15 else ROUGE, "Coûts réels constatés", court(c["depenses"]),
                      f'<span class="kpi-sous">{conso:.0f} % du budget · payé {court(payees_c)} · engagé {court(engagees_c)}</span>', None, DEVISE)
        k = st.columns(4)
        jl = g("jalons").assign()
        retard_j = int((jl.apply(etat_jalon, axis=1) == "En retard").sum()) if len(jl) else 0
        rk = g("risques")
        crit = int(((rk["statut"] == "Ouvert") & (rk["probabilite"] * rk["impact"] >= 15)).sum())
        with k[0]:
            carte_kpi("🧾", AQUA, "Situations validées", court(valide), f'<span class="kpi-sous">{valide / contrat * 100:.0f} % du contrat</span>' if contrat else "", None, DEVISE)
        with k[1]:
            carte_kpi("⏳", "#f97316", "Reste à facturer", court(max(contrat - valide, 0)), "", None, DEVISE)
        with k[2]:
            carte_kpi("🚩", ROUGE if retard_j else AQUA, "Jalons en retard", str(retard_j), f'<span class="kpi-sous">{len(jl)} jalon(s) au total</span>')
        with k[3]:
            carte_kpi("⚠️", ROUGE if crit else AQUA, "Risques critiques ouverts", str(crit), f'<span class="kpi-sous">{int((rk["statut"] == "Ouvert").sum())} risque(s) ouvert(s)</span>')
        gantt_phases(g("phases"))
        st.markdown("**Historique du projet**")
        domaines = st.pills("Domaine", ["Technique", "Financier", "Administratif"], selection_mode="multi", key=f"hist_dom_{cid}")
        h = historique_chantier(data, cid)
        if domaines:
            h = h[h["domaine"].isin(domaines)]
        tableau(h.head(60), dates=("date",), date="Date", domaine="Domaine", evenement="Événement")
        if len(h) > 60:
            st.caption(f"60 événements les plus récents sur {len(h)}.")

    with tabs[1]:
        st.caption("Phases dans l'ordre d'exécution. Le statut se déduit de l'avancement (0 % : à venir, 100 % : terminée).")

        def v_phase(p, ident):
            if p["date_debut"] and p["date_fin_prevue"] and p["date_fin_prevue"] < p["date_debut"]:
                return "La fin prévue ne peut pas précéder le début."
            if p["date_debut"] and p["date_fin_reelle"] and p["date_fin_reelle"] < p["date_debut"]:
                return "La fin réelle ne peut pas précéder le début."
            ph = data["phases"]
            if ((ph["chantier_id"] == cid) & (ph["phase"] == p["phase"]) & (ph["id"] != ident)).any():
                return f"La phase « {p['phase']} » existe déjà pour ce projet."
            return ""
        crud_chantier(data, "phases", cid, titre="Phases", prefixe="PH", libelle="phase", tri=("ordre", True), valider=v_phase,
                      champs=[{"col": "phase", "label": "Phase", "kind": "select", "options": phases_dispo},
                              {"col": "avancement", "label": "Avancement (%)", "kind": "int", "min": 0, "max": 100},
                              {"col": "date_debut", "label": "Début prévu", "kind": "date", "requis": True},
                              {"col": "date_fin_prevue", "label": "Fin prévue", "kind": "date", "requis": True},
                              {"col": "date_fin_reelle", "label": "Fin réelle", "kind": "date"}],
                      auto=lambda p: {"ordre": phases_dispo.index(p["phase"]) + 1 if p["phase"] in phases_dispo else 99,
                                      "statut": "Terminée" if p["avancement"] >= 100 else ("À venir" if p["avancement"] <= 0 else "En cours")},
                      colonnes=[("phase", "Phase"), ("date_debut", "Début"), ("date_fin_prevue", "Fin prévue"), ("date_fin_reelle", "Fin réelle"),
                                ("avancement", "Avancement"), ("statut", "Statut")], dates=("date_debut", "date_fin_prevue", "date_fin_reelle"), pourcents=("avancement",))

    with tabs[2]:
        st.caption("Étapes importantes du projet. Renseignez la date réelle quand le jalon est atteint ; un jalon dépassé non atteint passe « En retard ».")

        def calc_j(v):
            return v.assign(etat=v.apply(etat_jalon, axis=1)) if len(v) else v.assign(etat=[])
        crud_chantier(data, "jalons", cid, titre="Jalons", prefixe="JL", libelle="libelle", tri=("date_prevue", True), calc=calc_j,
                      champs=[{"col": "libelle", "label": "Jalon", "kind": "text", "requis": True, "max": 100},
                              {"col": "date_prevue", "label": "Date prévue", "kind": "date", "requis": True},
                              {"col": "date_reelle", "label": "Date réelle (si atteint)", "kind": "date"},
                              {"col": "commentaire", "label": "Commentaire", "kind": "text", "max": 200}],
                      auto=lambda p: {"statut": "Atteint" if p["date_reelle"] else "À venir"},
                      valider=lambda p, i: "La date réelle ne peut pas être dans le futur." if p["date_reelle"] and p["date_reelle"] > date.today() else "",
                      colonnes=[("libelle", "Jalon"), ("date_prevue", "Prévu le"), ("date_reelle", "Atteint le"), ("etat", "État"), ("commentaire", "Commentaire")],
                      dates=("date_prevue", "date_reelle"))

    with tabs[3]:
        st.caption("Consignez chaque jour : météo, effectif présent, travaux réalisés et incidents.")
        crud_chantier(data, "journal_chantier", cid, titre="Journal de chantier", prefixe="JC", libelle="travaux", tri=("date", False),
                      champs=[{"col": "date", "label": "Date", "kind": "date", "requis": True, "aujourdhui": True},
                              {"col": "meteo", "label": "Météo", "kind": "select", "options": METEO},
                              {"col": "effectif", "label": "Effectif présent", "kind": "int", "min": 0, "max": 500},
                              {"col": "travaux", "label": "Travaux réalisés", "kind": "area", "requis": True},
                              {"col": "incidents", "label": "Incidents / observations", "kind": "area"}],
                      auto_ajout=lambda p: {"auteur": utilisateur_courant()["nom"] or "système"},
                      valider=lambda p, i: "La date ne peut pas être dans le futur." if p["date"] > date.today() else "",
                      colonnes=[("date", "Date"), ("meteo", "Météo"), ("effectif", "Effectif"), ("travaux", "Travaux"), ("incidents", "Incidents"), ("auteur", "Auteur")],
                      dates=("date",))

    with tabs[4]:
        st.caption("Travaux exécutés (soumis par l'entreprise) et montants validés par le cabinet, mois par mois.")
        suivante = int(sit["numero"].max()) + 1 if len(sit) else 1

        def v_sit(p, ident):
            if p["montant_valide"] > p["montant_travaux"]:
                return "Le montant validé ne peut pas dépasser le montant des travaux exécutés."
            if p["statut"] in ("Validée", "Payée") and p["montant_valide"] <= 0:
                return "Une situation validée ou payée doit avoir un montant validé supérieur à zéro."
            s = data["situations"]
            if ((s["chantier_id"] == cid) & (s["numero"] == p["numero"]) & (s["id"] != ident)).any():
                return f"La situation n°{p['numero']:.0f} existe déjà."
            return ""
        crud_chantier(data, "situations", cid, titre="Situations de travaux", prefixe="SI", libelle="libelle", tri=("numero", True), valider=v_sit,
                      defauts={"numero": suivante}, montants=("montant_travaux", "montant_valide"), dates=("date",),
                      champs=[{"col": "numero", "label": "N° de situation", "kind": "int", "min": 1, "max": 999},
                              {"col": "date", "label": "Date", "kind": "date", "requis": True, "aujourdhui": True},
                              {"col": "libelle", "label": "Période / libellé", "kind": "text", "requis": True, "max": 100},
                              {"col": "statut", "label": "Statut", "kind": "select", "options": STATUTS_SITUATION},
                              {"col": "montant_travaux", "label": f"Travaux exécutés ({DEVISE})", "kind": "num", "positif": True, "step": 50000.0, "max": 1e12},
                              {"col": "montant_valide", "label": f"Montant validé ({DEVISE})", "kind": "num", "step": 50000.0, "max": 1e12}],
                      colonnes=[("numero", "N°"), ("date", "Date"), ("libelle", "Libellé"), ("montant_travaux", "Exécuté"), ("montant_valide", "Validé"), ("statut", "Statut")])
        if len(sit):
            fig = go.Figure()
            s2 = sit.sort_values("numero")
            fig.add_bar(x=[f"n°{n:.0f}" for n in s2["numero"]], y=s2["montant_travaux"], name="Exécuté", marker_color=BLEU)
            fig.add_bar(x=[f"n°{n:.0f}" for n in s2["numero"]], y=s2["montant_valide"], name="Validé", marker_color=AQUA)
            fig.update_layout(barmode="group")
            graphique(fig, f"Situations de travaux ({DEVISE})", 280)

    with tabs[5]:
        st.caption("Instructions officielles données à l'entreprise : démarrage, arrêt, modification, reprise.")
        os_ = g("ordres_service")

        def v_os(p, ident):
            o = data["ordres_service"]
            if ((o["chantier_id"] == cid) & (o["numero"].str.lower() == p["numero"].lower()) & (o["id"] != ident)).any():
                return f"L'ordre de service {p['numero']} existe déjà."
            return "" if re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9 ./_\-]{0,19}", p["numero"]) else "Le numéro ne doit contenir que lettres, chiffres, espaces et . / _ -."
        crud_chantier(data, "ordres_service", cid, titre="Ordres de service", prefixe="OS", libelle="objet", tri=("date", False), valider=v_os,
                      defauts={"numero": f"OS-{len(os_) + 1:02d}"}, dates=("date",),
                      champs=[{"col": "numero", "label": "Numéro", "kind": "text", "requis": True, "max": 20},
                              {"col": "date", "label": "Date", "kind": "date", "requis": True, "aujourdhui": True},
                              {"col": "objet", "label": "Objet", "kind": "text", "requis": True, "max": 120},
                              {"col": "emis_par", "label": "Émis par", "kind": "text", "max": 80},
                              {"col": "statut", "label": "Statut", "kind": "select", "options": STATUTS_OS},
                              {"col": "description", "label": "Instruction détaillée", "kind": "area"}],
                      colonnes=[("numero", "N°"), ("date", "Date"), ("objet", "Objet"), ("emis_par", "Émis par"), ("statut", "Statut")])

    with tabs[6]:
        st.caption("Modifications du contrat : seuls les avenants « Signé » modifient le montant et le délai du projet.")
        suivant = int(g("avenants")["numero"].max()) + 1 if len(g("avenants")) else 1

        def v_av(p, ident):
            a = data["avenants"]
            if ((a["chantier_id"] == cid) & (a["numero"] == p["numero"]) & (a["id"] != ident)).any():
                return f"L'avenant n°{p['numero']:.0f} existe déjà."
            if p["montant"] == 0 and p["delai_jours"] == 0:
                return "Un avenant doit modifier le montant ou le délai."
            return ""
        crud_chantier(data, "avenants", cid, titre="Avenants", prefixe="AV", libelle="objet", tri=("numero", True), valider=v_av,
                      defauts={"numero": suivant}, montants=("montant",), dates=("date",),
                      champs=[{"col": "numero", "label": "N° d'avenant", "kind": "int", "min": 1, "max": 99},
                              {"col": "date", "label": "Date", "kind": "date", "requis": True, "aujourdhui": True},
                              {"col": "objet", "label": "Objet", "kind": "text", "requis": True, "max": 120},
                              {"col": "statut", "label": "Statut", "kind": "select", "options": STATUTS_AVENANT},
                              {"col": "montant", "label": f"Variation de montant HT ({DEVISE}, négatif = moins-value)", "kind": "num", "min": -1e12, "max": 1e12, "step": 50000.0},
                              {"col": "delai_jours", "label": "Variation de délai (jours)", "kind": "int", "min": -365, "max": 730}],
                      colonnes=[("numero", "N°"), ("date", "Date"), ("objet", "Objet"), ("montant", "Montant HT"), ("delai_jours", "Délai (j)"), ("statut", "Statut")])
        st.info(f"Contrat initial {fcfa(prix_ht)} · avenants signés {fcfa(montant_av)} ({delai_av:+.0f} j) · **contrat révisé {fcfa(contrat)}**.")

    with tabs[7]:
        st.caption("Score = probabilité (1 à 5) × impact (1 à 5). Critique à partir de 15, élevé à partir de 8.")

        def calc_r(v):
            s = v["probabilite"] * v["impact"]
            return v.assign(score=s, niveau=[niveau_risque(x) for x in s])
        crud_chantier(data, "risques", cid, titre="Risques", prefixe="RK", libelle="description", tri=("score", False), calc=calc_r, dates=("date",),
                      champs=[{"col": "description", "label": "Risque identifié", "kind": "text", "requis": True, "max": 200},
                              {"col": "categorie", "label": "Catégorie", "kind": "select", "options": CATEGORIES_RISQUE},
                              {"col": "probabilite", "label": "Probabilité (1-5)", "kind": "int", "min": 1, "max": 5, "defaut": 3},
                              {"col": "impact", "label": "Impact (1-5)", "kind": "int", "min": 1, "max": 5, "defaut": 3},
                              {"col": "responsable", "label": "Responsable", "kind": "select", "options": [""] + noms_equipe(data), "libre": True},
                              {"col": "statut", "label": "Statut", "kind": "select", "options": STATUTS_RISQUE},
                              {"col": "mesure", "label": "Mesure de maîtrise", "kind": "area"}],
                      auto_ajout=lambda p: {"date": date.today()},
                      colonnes=[("description", "Risque"), ("categorie", "Catégorie"), ("score", "Score"), ("niveau", "Niveau"), ("responsable", "Responsable"), ("statut", "Statut"), ("mesure", "Mesure")])

    with tabs[8]:
        photos = g("photos").sort_values("date")
        if photos.empty:
            st.info("Aucune photo pour ce projet. Ajoutez-en depuis la page « Projets » (caméra ou fichier) : elles apparaîtront ici classées par date.")
        else:
            dates_photos = sorted({d_ for d_ in photos["date"].dropna().dt.date}, reverse=True)
            if len(dates_photos) >= 2:
                st.markdown("**Comparer l'évolution des travaux**")
                a, b = st.columns(2)
                d1 = a.selectbox("Avant", dates_photos, index=len(dates_photos) - 1, format_func=lambda d_: f"{d_:%d/%m/%Y}", key=f"cmp1_{cid}")
                d2 = b.selectbox("Après", dates_photos, index=0, format_func=lambda d_: f"{d_:%d/%m/%Y}", key=f"cmp2_{cid}")
                for col, jour in ((a, d1), (b, d2)):
                    p = photos[photos["date"].dt.date == jour].iloc[-1]
                    chemin = chemin_photo(p["fichier"])
                    if chemin:
                        col.image(str(chemin), caption=f"{jour:%d/%m/%Y} · {p['legende'] or p['fichier']}", **PLEINE_LARGEUR)
                    else:
                        col.warning(f"Fichier introuvable : {p['fichier']}")
            st.markdown("**Toutes les photos, par date**")
            grille = st.columns(4)
            for i, (_, p) in enumerate(photos.sort_values("date", ascending=False).iterrows()):
                chemin = chemin_photo(p["fichier"])
                with grille[i % 4]:
                    if chemin:
                        st.image(str(chemin), caption=f"{p['date']:%d/%m/%Y} · {p['legende'] or ''}", **PLEINE_LARGEUR)
                    else:
                        st.caption(f"{p['date']:%d/%m/%Y} : fichier introuvable ({p['fichier']})")

    with tabs[9]:
        st.caption("Réception provisoire puis définitive, avec les réserves à lever.")

        def v_rc(p, ident):
            fait = p["statut"] != "Planifiée"
            if fait and not p["date_reelle"]:
                return "Indiquez la date de réalisation de la réception."
            if not fait and p["date_reelle"]:
                return "Une réception avec une date réelle ne peut plus être « Planifiée »."
            if p["statut"] == "Réalisée avec réserves" and not p["reserves"]:
                return "Listez les réserves d'une réception « avec réserves »."
            if p["date_reelle"] and p["date_reelle"] > date.today():
                return "La date de réalisation ne peut pas être dans le futur."
            return ""
        crud_chantier(data, "receptions", cid, titre="Réceptions", prefixe="RC", libelle="type", tri=("date_prevue", True), valider=v_rc,
                      dates=("date_prevue", "date_reelle"),
                      champs=[{"col": "type", "label": "Type", "kind": "select", "options": TYPES_RECEPTION},
                              {"col": "statut", "label": "Statut", "kind": "select", "options": STATUTS_RECEPTION},
                              {"col": "date_prevue", "label": "Date prévue", "kind": "date", "requis": True},
                              {"col": "date_reelle", "label": "Date réelle", "kind": "date"},
                              {"col": "reserves", "label": "Réserves", "kind": "area"},
                              {"col": "observations", "label": "Observations", "kind": "area"}],
                      colonnes=[("type", "Type"), ("date_prevue", "Prévue le"), ("date_reelle", "Réalisée le"), ("statut", "Statut"), ("reserves", "Réserves")])


# =============================================================================
# 12 septies. PILOTAGE STRATÉGIQUE : RECOMMANDATIONS ET VUES DU DASHBOARD
# =============================================================================
def recommandations(data: dict) -> list[dict]:
    """Actions prioritaires déduites des données, classées par urgence."""
    auj = pd.Timestamp(date.today())
    res: list[dict] = []

    def r(niveau, titre, detail, page, action):
        res.append({"niveau": niveau, "titre": titre, "detail": detail, "page": page, "action": action})

    dv, cl = data["devis"], data["clients"]
    seuil = auj - timedelta(days=int(PARAM["relance_jours"]))
    relance = dv[(dv["statut"] == "En attente") & (dv["date_devis"] <= seuil)]
    if len(relance):
        r("attention", f"{len(relance)} devis nécessitent une relance", f"{fcfa(relance['prix_ttc'].sum())} en attente depuis plus de {int(PARAM['relance_jours'])} jours", "devis", "Relancer les clients")
    sf = situation_factures(data)
    fr_ret = sf[sf["statut_paiement"] == "En retard"]
    if len(fr_ret):
        r("critique" if int(fr_ret["jours_retard"].max()) > 30 else "attention", f"{len(fr_ret)} facture(s) échue(s) impayée(s)", f"{fcfa(fr_ret['reste'].sum())} à encaisser", "factures", "Relancer et encaisser")
    a_fact = echeances_a_facturer(data)
    a_fact = a_fact[a_fact["date_echeance"] < auj]
    if len(a_fact):
        r("attention", f"{len(a_fact)} échéance(s) échue(s) sans facture", f"{fcfa(a_fact['montant'].sum())} à facturer", "factures", "Émettre les factures")
    if not dv.empty:
        pt = prevision_tresorerie(data)
        if pt["besoin"] > 0:
            r("critique", "Besoin de financement prévu", f"{fcfa(pt['besoin'])} dès {pt['premier_mois_negatif']:%m/%Y}", "finance", "Voir la trésorerie")
    ch = suivi_chantiers(data)
    rent = rentabilite_chantiers(data)
    if not rent.empty:
        risque = rent[(rent["etat"] != "Terminé") & ((rent["depenses"] > rent["budget"]) | (rent["conso"] > rent["avancement"] + 15)) & (rent["budget"] > 0)]
        if len(risque):
            r("critique", f"{len(risque)} projet(s) présentent un risque de dépassement budgétaire", ", ".join(risque["nom"].head(2)) + ("…" if len(risque) > 2 else ""), "budget", "Vérifier les dépenses")
    for _, c in ch[ch["etat"] != "Terminé"].iterrows():
        _, dl = delai_avenants_signes(data, c["id"])
        pf = prevision_fin(c, dl)
        if pf["fiable"] and pf["ecart"] > 15:
            r("attention", f"{c['nom']} : livraison estimée avec {pf['ecart']} jours de retard", f"Fin estimée {pf['estimee']:%d/%m/%Y} pour {pf['contractuelle']:%d/%m/%Y} prévu", "fiche_chantier", "Revoir le planning")
    eo = echeances_ouvertes(data)
    proches = eo[(eo["date_echeance"] >= auj) & (eo["date_echeance"] <= auj + timedelta(days=7))]
    if len(proches):
        r("info", f"{len(proches)} échéance(s) client arrivent à terme cette semaine", fcfa(proches["restant"].sum()), "paiements", "Préparer l'encaissement")
    situ = situation_paiements(data)
    imp = situ[situ["echu_impaye"] > 0]
    if len(imp):
        r("critique", f"{len(imp)} client(s) en impayé", f"{fcfa(imp['echu_impaye'].sum())} échus", "finance", "Lancer le recouvrement")
    mk = data["marketing"]
    if not mk.empty:
        depuis = mk["date"].min()
        perf = performance(dv[dv["date_devis"] >= depuis], cl, "source").set_index("source")
        for source, dep in mk.groupby("source")["montant"].sum().sort_values(ascending=False).items():
            signes = float(perf["signes"].get(source, 0)) if source in perf.index else 0.0
            if dep >= 100000 and signes == 0:
                r("attention", f"Source « {source} » : {fcfa(dep)} dépensés, aucun contrat signé", "Dépense marketing sans retour mesuré", "marketing", "Revoir ce canal")
                break
    jl = data["jalons"]
    retard = jl[jl["date_reelle"].isna() & (jl["date_prevue"] < auj)]
    if len(retard):
        r("attention", f"{len(retard)} jalon(s) de projet en retard", ", ".join(retard["libelle"].head(2)), "fiche_chantier", "Voir les jalons")
    rk = data["risques"]
    crit = rk[(rk["statut"] == "Ouvert") & (rk["probabilite"] * rk["impact"] >= 15)]
    if len(crit):
        r("critique", f"{len(crit)} risque(s) de projet critique(s) ouvert(s)", ", ".join(crit["description"].head(2)), "fiche_chantier", "Traiter les risques")
    sit = data["situations"]
    a_valider = sit[sit["statut"] == "Soumise"]
    if len(a_valider):
        r("info", f"{len(a_valider)} situation(s) de travaux à valider", fcfa(a_valider["montant_travaux"].sum()), "fiche_chantier", "Valider les situations")
    prop = data["avenants"][data["avenants"]["statut"] == "Proposé"]
    if len(prop):
        r("info", f"{len(prop)} avenant(s) en attente de décision", fcfa(prop["montant"].sum()), "fiche_chantier", "Trancher")
    tk = data["taches"]
    tard = tk[(tk["statut"] != "Terminé") & tk["date_echeance"].notna() & (tk["date_echeance"] < auj)]
    if len(tard):
        r("attention", f"{len(tard)} tâche(s) en retard", ", ".join(tard["titre"].head(2)), "taches", "Relancer l'équipe")
    en_ligne = cl[(cl["source"] == SOURCE_EN_LIGNE) & (cl["date_creation"] >= auj - pd.Timedelta(days=14))]
    non_contactes = en_ligne[~en_ligne["id"].isin(set(data["interactions"]["client_id"]))]
    if len(non_contactes):
        r("attention", f"{len(non_contactes)} nouveau(x) client(s) en ligne à rappeler", ", ".join(non_contactes["nom"].head(2)), "clients", "Rappeler")
    ordre = {"critique": 0, "attention": 1, "info": 2}
    return sorted(res, key=lambda x: ordre[x["niveau"]])


def bloc_recommandations(data: dict, limite: int = 6) -> None:
    liste = recommandations(data)
    icones = {"critique": "🔴", "attention": "🟠", "info": "🔵"}
    with st.container(border=True):
        st.markdown('<div class="carte-titre">🎯 Recommandations et actions prioritaires</div>', unsafe_allow_html=True)
        if not liste:
            st.success("Rien d'urgent : tout est sous contrôle.")
            return
        st.caption(f"{len(liste)} point(s) demandent votre attention. Les plus urgents d'abord.")
        for i, x in enumerate(liste[:limite]):
            a, b = st.columns([6, 1.4], vertical_alignment="center")
            a.markdown(f"{icones[x['niveau']]} **{x['titre']}**  \n<span class='kpi-sous'>{html.escape(x['detail'])}</span>", unsafe_allow_html=True)
            if x["page"] in PAGES:
                b.page_link(PAGES[x["page"]], label=x["action"])
        if len(liste) > limite:
            with st.expander(f"Voir les {len(liste) - limite} autre(s)"):
                for x in liste[limite:]:
                    st.markdown(f"{icones[x['niveau']]} **{x['titre']}** : {x['detail']}")


def pilotage_strategique(data: dict, p: dict) -> None:
    """Quatre vues : financière, commerciale, opérationnelle, décisionnelle."""
    debut, fin, auj = p["debut"], p["fin"], p["auj"]
    dv, cl, ch, situ, dep = data["devis"], data["clients"], p["ch"], p["situ"], depenses_caisse(data)
    st.subheader("Pilotage stratégique" + (f" · {p['libelle']}" if p["libelle"] else ""))
    t1, t2, t3, t4 = st.tabs(["💰 Vue financière", "📈 Vue commerciale", "🏗️ Vue opérationnelle", "🎯 Vue décisionnelle"])
    signes, pai = p["signes"], p["pai"]
    dep_p = dep[dep["date"].between(debut, fin)]["montant"].sum()
    rent = rentabilite_chantiers(data)

    with t1:
        termines = ch[ch["date_fin_reelle"].between(debut, fin)] if not ch.empty else ch
        marge_prev = signes["prix_ht"].sum() - signes["cout_revient"].sum()
        marge_reelle = float(rent[rent["id"].isin(termines["id"])]["marge_reelle"].sum()) if not rent.empty and len(termines) else 0.0
        encaisse = pai["montant"].sum()
        lignes = [("📊", VIOLET, "CA signé HT", signes["prix_ht"].sum(), "contrats signés sur la période"),
                  ("📑", BLEU, "Contrats TTC", signes["prix_ttc"].sum(), f"{len(signes)} contrat(s)"),
                  ("💰", AQUA, "Encaissements reçus", encaisse, "paiements réellement reçus"),
                  ("⏳", "#f97316", "Créances clients", situ["reste"].sum(), "reste dû à ce jour"),
                  ("💸", JAUNE, "Dépenses totales", dep_p, "toutes catégories"),
                  ("🧮", AQUA if encaisse - dep_p >= 0 else ROUGE, "Résultat de trésorerie", encaisse - dep_p, "encaissé moins dépensé"),
                  ("📈", VIOLET, "Marge prévisionnelle", marge_prev, f"{marge_prev / signes['prix_ht'].sum() * 100:.1f} % du CA".replace(".", ",") if signes["prix_ht"].sum() else ""),
                  ("✅", CYAN, "Marge réalisée", marge_reelle, f"{len(termines)} projet(s) terminé(s)")]
        for ligne in (lignes[:4], lignes[4:]):
            cols = st.columns(4)
            for col, (ico, coul, titre, val, sous) in zip(cols, ligne):
                with col:
                    carte_kpi(ico, coul, titre, court(val), f'<span class="kpi-sous">{sous}</span>', None, DEVISE)

    with t2:
        prospects = cl[cl["date_creation"].between(debut, fin)]
        emis, acceptes = p["emis"], signes
        refuses = p["refuses"]
        tranches = len(acceptes) + len(refuses)
        attente = dv[dv["statut"] == "En attente"]
        tous = dv[dv["statut"] == "Validé"]
        premiers = tous.groupby("client_id")["date_decision"].min() if len(tous) else pd.Series(dtype="datetime64[ns]")
        acquis = int(premiers.between(debut, fin).sum()) if len(premiers) else 0
        scores, _, _ = scorer_devis(dv, cl)
        pondere = float(scores["valeur_attendue"].sum()) if scores is not None else None
        vals = [("🧑‍💼", BLEU, "Nouveaux prospects", str(len(prospects)), "fiches clients créées"),
                ("🧾", VIOLET, "Devis émis", str(len(emis)), court(emis["prix_ttc"].sum()) + " TTC"),
                ("✅", AQUA, "Devis acceptés", str(len(acceptes)), f"{len(refuses)} refusé(s)"),
                ("🎯", CYAN, "Taux de conversion", f"{len(acceptes) / tranches * 100:.0f} %" if tranches else "-", f"{tranches} devis tranchés"),
                ("💼", JAUNE, "Portefeuille commercial", court(attente["prix_ht"].sum()),
                 f"{len(attente)} devis en attente" + (f" · pondéré {court(pondere)}" if pondere is not None else "")),
                ("🤝", "#ec4899", "Clients acquis", str(acquis), "premier contrat signé sur la période")]
        for ligne in (vals[:3], vals[3:]):
            for col, (ico, coul, titre, val, sous) in zip(st.columns(3), ligne):
                with col:
                    carte_kpi(ico, coul, titre, val, f'<span class="kpi-sous">{html.escape(sous)}</span>', None, DEVISE if "portefeuille" in titre.lower() else "")

    with t3:
        actifs = ch[ch["etat"].isin(["Dans les délais", "À risque", "En retard", "À venir"])] if not ch.empty else ch
        termines_p = ch[ch["date_fin_reelle"].between(debut, fin)] if not ch.empty else ch
        tk = data["taches"]
        tard = tk[(tk["statut"] != "Terminé") & tk["date_echeance"].notna() & (tk["date_echeance"] < auj)]
        depasse = rent[(rent["etat"] != "Terminé") & (rent["budget"] > 0) & (rent["depenses"] > rent["budget"])] if not rent.empty else rent
        vals = [("🏗️", BLEU, "Projets en cours", str(len(actifs)), ""), ("🏁", AQUA, "Projets terminés", str(len(termines_p)), "sur la période"),
                ("🚨", ROUGE, "Projets en retard", str(int((ch["etat"] == "En retard").sum()) if not ch.empty else 0), "à ce jour"),
                ("⚠️", JAUNE, "Projets à risque", str(int((ch["etat"] == "À risque").sum()) if not ch.empty else 0), "avancement en retard sur le calendrier"),
                ("⏰", "#f97316", "Tâches en retard", str(len(tard)), "échéance dépassée"),
                ("💥", ROUGE, "Dépassements budgétaires", str(len(depasse)), "dépenses > coût de revient prévu")]
        for ligne in (vals[:3], vals[3:]):
            for col, (ico, coul, titre, val, sous) in zip(st.columns(3), ligne):
                with col:
                    carte_kpi(ico, coul, titre, val, f'<span class="kpi-sous">{sous}</span>')
        g1, g2, g3 = st.columns([1, 1, 1.6])
        budget_actif = float(rent[rent["etat"] != "Terminé"]["budget"].sum()) if not rent.empty else 0.0
        dep_actif = float(rent[rent["etat"] != "Terminé"]["depenses"].sum()) if not rent.empty else 0.0
        taux = float(actifs["avancement"].mean()) if len(actifs) else 0.0
        for col, titre, val, coul in ((g1, "Avancement moyen", taux, BLEU), (g2, "Budget consommé", dep_actif / budget_actif * 100 if budget_actif else 0, JAUNE)):
            with col.container(border=True):
                fig = go.Figure(go.Indicator(mode="gauge+number", value=min(val, 150), number=dict(suffix=" %", font=dict(size=30)),
                                             gauge=dict(axis=dict(range=[0, 100]), bar=dict(color=coul), bgcolor="#1e293b", borderwidth=0)))
                graphique(fig, titre, 230, showlegend=False, margin=dict(l=20, r=20, t=60, b=10))
        with g3.container(border=True):
            st.markdown('<div class="carte-titre">Prochains jalons</div>', unsafe_allow_html=True)
            jl = data["jalons"]
            suivants = jl[jl["date_reelle"].isna()].sort_values("date_prevue").head(8)
            if suivants.empty:
                st.info("Aucun jalon à venir. Ajoutez-en dans « Fiche projet ».")
            else:
                noms = data["chantiers"].set_index("id")["nom"]
                vue = suivants.assign(chantier=suivants["chantier_id"].map(noms), etat=suivants.apply(etat_jalon, axis=1))
                tableau(vue, dates=("date_prevue",), chantier="Projet", libelle="Jalon", date_prevue="Prévu le", etat="État")

    with t4:
        bloc_recommandations(data, limite=12)


# ---------------------------------------------------------------- PARAMÈTRES
def bloc_securite_compte(data: dict, moi: dict) -> None:
    """Sessions et double authentification du compte connecté (mode réel)."""
    ligne = data["utilisateurs"][data["utilisateurs"]["identifiant"] == moi["identifiant"]]
    if ligne.empty:
        return
    l = ligne.iloc[0]
    st.markdown("**Sécurité du compte**")
    obligatoire = l["role"] in config_securite()["mfa_roles"]
    if l["mfa_actif"] == "oui":
        st.success("Double authentification activée" + (" (obligatoire pour votre rôle)." if obligatoire else "."))
        if not obligatoire:
            with st.form(cle("form_mfa_off")):
                mdp_off = st.text_input("Mot de passe pour désactiver", type="password")
                if st.form_submit_button("Désactiver la double authentification"):
                    if not verifier(mdp_off, l["mot_de_passe"]):
                        time.sleep(1.0)
                        st.error("Mot de passe incorrect.")
                    else:
                        modifier(lambda d: (maj(d, "utilisateurs", l["id"], {"mfa_actif": "", "mfa_secret": "", "mfa_codes": "", "mfa_pas": 0}), ["utilisateurs"])[1],
                                 action="Double authentification désactivée", ignorer_droits=True, permission="compte.mfa")
                        flash("Double authentification désactivée.")
    else:
        if st.session_state.get("codes_mfa_compte"):
            afficher_codes_secours(st.session_state.pop("codes_mfa_compte"))
        else:
            with st.expander("Activer la double authentification"):
                st.session_state.setdefault("secret_mfa_compte", nouveau_secret_totp())
                codes = formulaire_activation_mfa(l["identifiant"], st.session_state["secret_mfa_compte"], "form_mfa_on")
                if codes:
                    st.session_state.pop("secret_mfa_compte", None)
                    st.session_state["codes_mfa_compte"] = codes
                    st.rerun()
    if st.button("Me déconnecter de tous les appareils", key=cle("btn_deco_tous")):
        modifier(lambda d: (reviser_session(d, l["id"]), ["utilisateurs"])[1], action="Déconnexion de toutes les sessions",
                 ignorer_droits=True, permission="compte.session")
        fermer_session("Toutes vos sessions ont été fermées.")


def page_parametres() -> None:
    data = charger()
    entete_page("Paramètres", "Identité du cabinet, valeurs par défaut et compte", data)
    moi = utilisateur_courant()
    admin = moi["role"] == "Administrateur"
    t1, t2, t3, t5, t4 = st.tabs(["Cabinet", "Valeurs par défaut", "Mon compte", "Listes de choix", "Données"])

    with t1:
        if not admin:
            st.info("Seul un administrateur peut modifier l'identité du cabinet.")
        with st.form(cle("form_cabinet")):
            a, b = st.columns(2)
            v = {"cabinet_nom": a.text_input("Nom du cabinet", CABINET["nom"], disabled=not admin),
                 "cabinet_adresse": b.text_input("Adresse", CABINET["adresse"], disabled=not admin),
                 "cabinet_telephone": a.text_input("Téléphone", CABINET["telephone"], disabled=not admin),
                 "cabinet_email": b.text_input("E-mail", CABINET["email"], disabled=not admin),
                 "cabinet_ifu": a.text_input("IFU", CABINET["ifu"], disabled=not admin),
                 "cabinet_whatsapp": b.text_input("WhatsApp du cabinet", CABINET["whatsapp"], disabled=not admin,
                                                  help="Numéro proposé aux clients (vide = le téléphone du cabinet)."),
                 "cabinet_email_alertes": a.text_input("E-mail qui reçoit les nouveaux clients", CABINET["email_alertes"], disabled=not admin,
                                                       help="Vide = l'e-mail du cabinet.")}
            if st.form_submit_button("Enregistrer", type="primary", disabled=not admin):
                erreurs = []
                v["cabinet_nom"], e = verifier_nom(v["cabinet_nom"], "Cabinet", "Le nom du cabinet")
                erreurs.append(e)
                v["cabinet_telephone"], e = verifier_telephone(v["cabinet_telephone"], True)
                erreurs.append(e)
                v["cabinet_whatsapp"], e = verifier_telephone(v["cabinet_whatsapp"], False)
                erreurs.append(("WhatsApp : " + e) if e else "")
                v["cabinet_email"], e = verifier_email(v["cabinet_email"])
                erreurs.append(e)
                v["cabinet_email_alertes"], e = verifier_email(v["cabinet_email_alertes"])
                erreurs.append(("E-mail des alertes : " + e) if e else "")
                v["cabinet_adresse"] = espaces(v["cabinet_adresse"])
                if len(v["cabinet_adresse"]) > 120:
                    erreurs.append("L'adresse est trop longue (120 caractères maximum).")
                v["cabinet_ifu"] = re.sub(r"\s", "", v["cabinet_ifu"]).upper()
                if v["cabinet_ifu"] and not re.fullmatch(r"[A-Z0-9]{5,20}", v["cabinet_ifu"]):
                    erreurs.append("L'IFU ne doit contenir que des lettres et chiffres (5 à 20 caractères).")
                erreurs = [x for x in erreurs if x]
                if erreurs:
                    st.error(erreurs[0])
                else:
                    modifier(lambda d: enregistrer_parametres(d, v), action="Identité du cabinet modifiée")
                    flash("Identité du cabinet enregistrée. Elle apparaît sur les devis et rapports PDF.")
        st.markdown("##### Notifications par e-mail (nouveaux clients en ligne)")
        if config_smtp():
            st.success(f"E-mail configuré. Les nouveaux clients sont envoyés à : {destinataire_alertes()}")
            if admin and st.button("Envoyer un e-mail de test", key="test_smtp"):
                with st.spinner("Envoi en cours…"):
                    ok, info = envoyer_email("Test PILOT-CABINET", "Ceci est un e-mail de test : les notifications fonctionnent.")
                (st.success if ok else st.error)(info)
        else:
            st.warning("E-mail non configuré : les nouveaux clients restent visibles dans l'outil (alertes), mais aucun e-mail n'est envoyé. "
                       "Ajoutez une section [smtp] dans .streamlit/secrets.toml (voir l'en-tête de app.py).")

    with t2:
        with st.form(cle("form_defauts")):
            a, b, c = st.columns(3)
            v = {"tva": a.number_input("TVA (%)", 0.0, 50.0, float(PARAM["tva"]), disabled=not admin),
                 "marge": b.number_input("Marge par défaut (%)", 0.0, 200.0, float(PARAM["marge"]), disabled=not admin),
                 "frais_generaux": c.number_input("Frais généraux par défaut (%)", 0.0, 100.0, float(PARAM["frais_generaux"]), disabled=not admin),
                 "acompte": a.number_input("Acompte à la signature (%)", 0.0, 100.0, float(PARAM["acompte"]), disabled=not admin),
                 "intermediaire": b.number_input("Situation intermédiaire (%)", 0.0, 100.0, float(PARAM["intermediaire"]), disabled=not admin),
                 "relance_jours": c.number_input("Relancer un devis après (jours)", 1.0, 90.0, float(PARAM["relance_jours"]), disabled=not admin)}
            if st.form_submit_button("Enregistrer les valeurs", type="primary", disabled=not admin):
                if v["acompte"] + v["intermediaire"] > 100:
                    st.error("L'acompte et la situation intermédiaire dépassent 100 %.")
                else:
                    modifier(lambda d: enregistrer_parametres(d, {k_: str(x) for k_, x in v.items()}), action="Valeurs par défaut modifiées")
                    flash("Valeurs par défaut enregistrées.")
        st.caption("Ces valeurs préremplissent les nouveaux devis, les échéanciers et le seuil de relance.")

    with t3:
        st.markdown(f"**Nom :** {moi['nom'] or '-'}  \n**Identifiant :** {moi['identifiant'] or '-'}  \n**Rôle :** {moi['role']}")
        if est_demo():
            st.info("Mode démonstration : le changement de mot de passe est disponible avec vos vraies données.")
        else:
            with st.form(cle("form_mdp")):
                ancien = st.text_input("Mot de passe actuel", type="password")
                nouveau = st.text_input("Nouveau mot de passe (8 caractères minimum)", type="password")
                confirmation = st.text_input("Confirmer le nouveau mot de passe", type="password")
                if st.form_submit_button("Changer mon mot de passe", type="primary"):
                    ligne = data["utilisateurs"][data["utilisateurs"]["identifiant"] == moi["identifiant"]]
                    erreur = verifier_mot_de_passe_fort(nouveau, confirmation, moi["identifiant"], moi["nom"])
                    if ligne.empty or not verifier(ancien, ligne.iloc[0]["mot_de_passe"]):
                        time.sleep(1.0)
                        st.error("Le mot de passe actuel est incorrect.")
                    elif erreur:
                        st.error(erreur)
                    else:
                        uid = ligne.iloc[0]["id"]
                        nv = int(ligne.iloc[0]["session_v"]) + 1  # ferme les autres sessions de ce compte
                        modifier(lambda d: (maj(d, "utilisateurs", uid, {"mot_de_passe": hacher(nouveau), "session_v": nv}), ["utilisateurs"])[1],
                                 action="Mot de passe modifié", ignorer_droits=True, permission="compte.mot_de_passe")
                        st.session_state.user["session_v"] = nv
                        prevenir_changement_mdp(ligne.iloc[0].to_dict())
                        flash("Mot de passe modifié. Les autres sessions ont été fermées.")
            bloc_securite_compte(data, moi)

    with t5:
        st.caption("Les modalités saisies avec « Autre » s'ajoutent ici automatiquement. Un administrateur peut retirer une modalité ajoutée tant qu'aucune fiche ne l'utilise.")
        titres = {"source": "Source des clients et canaux marketing", "motif_refus": "Motifs de refus des devis", "poste": "Postes de l'équipe",
                  "categorie_doc": "Catégories de documents", "type_projet": "Types de projet"}
        for nom_liste, titre_liste in titres.items():
            ajoutees = modalites_ajoutees(data, nom_liste)
            with st.container(border=True):
                st.markdown(f"**{titre_liste}**")
                st.markdown(" ".join(f'<span class="pastille" style="background:{BLEU if cle_norm(o) in {cle_norm(x) for x in ajoutees} else GRIS}">{html.escape(o)}</span>'
                                     for o in options_modalites(data, nom_liste)) + ' <span class="pastille" style="background:#475569">Autre</span>', unsafe_allow_html=True)
                if ajoutees:
                    a, b = st.columns([3, 1], vertical_alignment="bottom")
                    retirer = a.selectbox("Retirer une modalité ajoutée", ajoutees, key=f"rm_{nom_liste}")
                    utilisee = any(cle_norm(x) == cle_norm(retirer) for t_, c_ in LISTES_MODALITES[nom_liste][1] for x in data[t_][c_])
                    if utilisee:
                        a.caption("Utilisée par des fiches existantes : impossible de la retirer.")
                    if b.button("Retirer", key=f"rmb_{nom_liste}", disabled=not admin or utilisee, **PLEINE_LARGEUR):
                        reste = "|".join(x for x in ajoutees if x != retirer)
                        modifier(lambda d, n=nom_liste, v=reste: (maj(d, "parametres", f"liste_{n}", {"valeur": v}), ["parametres"])[1],
                                 action=f"Modalité « {retirer} » retirée de la liste {nom_liste}")
                        flash("Modalité retirée.")
        st.caption("Bleu : ajoutée par vos soins. Gris : liste de départ ou déjà utilisée dans vos données.")

    with t4:
        lignes = pd.DataFrame({"Table": list(SCHEMA), "Lignes": [len(data[t]) for t in SCHEMA]})
        a, b = st.columns(2)
        a.markdown(f"**Stockage :** {'Google Sheets' if mode_sheets() else 'Fichier Excel ' + FICHIER_DONNEES.name}  \n"
                   f"**Sauvegardes :** {len(lister_sauvegardes())} fichier(s)  \n**Version de Streamlit :** {st.__version__}")
        if "admin" in PAGES:
            a.page_link(PAGES["admin"], label="Sauvegardes, restauration et journal")
        if "reporting" in ROLES[moi["role"]]["pages"]:
            a.download_button("Exporter toutes les données (Excel)", export_excel(data), f"pilot_cabinet_{date.today():%Y%m%d}.xlsx", key="dl_param_export")
        b.dataframe(lignes, hide_index=True, **PLEINE_LARGEUR)



# =============================================================================
# 13. APPLICATION
# =============================================================================
def controle_acces() -> None:
    attendu = lire_secret("app_password")
    if not attendu or st.session_state.get("connecte"):
        return
    st.title("PILOT-CABINET")
    saisi = st.text_input("Code d'accès", type="password")
    if saisi:
        if hmac.compare_digest(saisi.encode(), str(attendu).encode()):
            st.session_state.connecte = True
            st.rerun()
        st.error("Code incorrect.")
    st.stop()


# =============================================================================
# ESPACE CLIENT : e-mail de notification, inscription, auto-service
# =============================================================================
def config_smtp() -> dict | None:
    """Section [smtp] des secrets ; None si absente ou incomplète."""
    cfg = lire_secret("smtp")
    try:
        cfg = {k: cfg[k] for k in cfg}
    except Exception:
        return None
    if not (cfg.get("host") and cfg.get("user") and cfg.get("password")):
        return None
    return cfg


def destinataire_alertes() -> str:
    cfg = config_smtp() or {}
    return str(cfg.get("notify_to") or CABINET["email_alertes"] or CABINET["email"] or "").strip()


def ligne_entete(valeur: str) -> str:
    """Valeur d'en-tête e-mail sans saut de ligne (anti-injection d'en-têtes)."""
    return re.sub(r"[\r\n]+", " ", str(valeur)).strip()


def envoyer_email(sujet: str, texte: str, html_corps: str = "", destinataire: str = "") -> tuple[bool, str]:
    """Envoie un e-mail via le serveur SMTP configuré. Renvoie (réussi, message). Ne divulgue jamais le mot de passe."""
    cfg = config_smtp()
    if not cfg:
        return False, "e-mail non configuré (section [smtp] absente des secrets)"
    dest = ligne_entete(destinataire or destinataire_alertes())
    if not re.fullmatch(r"[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+", dest):
        return False, "adresse de destination du cabinet absente ou invalide (voir Paramètres > Cabinet)"
    msg = EmailMessage()
    msg["Subject"] = ligne_entete(sujet)[:200]
    msg["From"] = ligne_entete(cfg.get("from") or cfg["user"])
    msg["To"] = dest
    msg.set_content(texte)
    if html_corps:
        msg.add_alternative(html_corps, subtype="html")
    try:
        port = int(cfg.get("port") or 587)
        securite = str(cfg.get("security") or "starttls").lower()
        contexte = ssl.create_default_context()
        if securite == "ssl":
            serveur = smtplib.SMTP_SSL(str(cfg["host"]), port, timeout=12, context=contexte)
        else:
            serveur = smtplib.SMTP(str(cfg["host"]), port, timeout=12)
        with serveur:
            if securite == "starttls":
                serveur.starttls(context=contexte)
            if securite != "none":
                serveur.login(str(cfg["user"]), str(cfg["password"]))
            serveur.send_message(msg)
        return True, f"E-mail envoyé à {dest}"
    except smtplib.SMTPAuthenticationError:
        return False, "identifiants SMTP refusés par le serveur"
    except Exception as e:  # réseau, délai dépassé, TLS…
        return False, f"serveur de messagerie injoignable ({type(e).__name__})"


def notifier_cabinet(sujet: str, titre: str, c: dict, ref: str) -> tuple[bool, str]:
    """E-mail détaillé au cabinet à propos d'un client (nouveau, modifié ou supprimé)."""
    esc = lambda v: html.escape(str(v or "—"))
    maintenant = f"{datetime.now():%d/%m/%Y à %H:%M}"
    wa = lien_whatsapp(c.get("telephone", ""), f"Bonjour {c.get('nom', '')}, ici {CABINET['nom']}. Nous avons bien reçu votre demande.")
    champs = [("Référence", ref), ("Nom", c.get("nom")), ("Type", c.get("type")), ("Téléphone", c.get("telephone")),
              ("E-mail", c.get("email")), ("Ville / quartier", c.get("ville")), ("Origine", c.get("source") or SOURCE_EN_LIGNE),
              ("Date", maintenant), ("Message / besoin", c.get("message"))]
    texte = titre + "\n\n" + "\n".join(f"{k} : {v or '—'}" for k, v in champs)
    if wa:
        texte += f"\n\nRépondre sur WhatsApp : {wa}"
    lignes = "".join(f'<tr><td style="padding:6px 12px;color:#667;border-bottom:1px solid #eee">{html.escape(k)}</td>'
                     f'<td style="padding:6px 12px;border-bottom:1px solid #eee"><b>{esc(v)}</b></td></tr>' for k, v in champs)
    bouton = (f'<p><a href="{html.escape(wa)}" style="background:#25D366;color:#fff;padding:10px 18px;border-radius:6px;'
              f'text-decoration:none">Répondre sur WhatsApp</a></p>') if wa else ""
    corps = (f'<div style="font-family:Arial,sans-serif;max-width:560px"><h2 style="color:#0b5ed7">{html.escape(titre)}</h2>'
             f'<table style="border-collapse:collapse;width:100%">{lignes}</table>{bouton}'
             f'<p style="color:#889;font-size:12px">Message automatique de PILOT-CABINET.</p></div>')
    return envoyer_email(sujet, texte, corps)


def nettoyer_saisie(v: str, maxi: int = 200) -> str:
    """Retire les caractères de contrôle et borne la longueur d'une saisie libre."""
    v = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", str(v or "")).strip()
    return v[:maxi]


# -----------------------------------------------------------------------------
# Contrôle de saisie : chaque champ n'accepte que le format qui correspond à sa nature
# -----------------------------------------------------------------------------
MOTS_DE_PASSE_FAIBLES = {"motdepasse", "password", "azerty123", "qwerty123", "12345678", "123456789", "password1", "motdepasse1",
                         "azertyuiop", "abcd1234", "11111111", "00000000", "admin123", "burkina123", "ouaga123"}


def espaces(v: str) -> str:
    return re.sub(r"\s+", " ", str(v or "")).strip()


def verifier_nom(nom: str, type_: str = "Particulier", libelle: str = "Le nom") -> tuple[str, str]:
    """Personne : lettres, espaces, apostrophes, tirets, points (pas de chiffres). Organisation : chiffres et & , ( ) / admis."""
    nom = espaces(nom)
    if not nom:
        return "", f"{libelle} est obligatoire."
    if len(nom) > 80:
        return "", f"{libelle} est trop long (80 caractères maximum)."
    if sum(c.isalpha() for c in nom) < 2:
        return "", f"{libelle} doit contenir au moins 2 lettres."
    if type_ == "Particulier":
        if not re.fullmatch(r"[^\W\d_]+(?:[ '’.\-]{1,2}[^\W\d_]+)*\.?", nom):
            return "", f"{libelle} ne doit contenir que des lettres, espaces, apostrophes, tirets ou points (pas de chiffres ni de symboles)."
    elif not re.fullmatch(r"[\w][\w &'’.,()/\-]*", nom):
        return "", f"{libelle} contient des caractères non autorisés (lettres, chiffres, espaces et & ' . , ( ) / - seulement)."
    return nom, ""


def verifier_telephone(tel: str, obligatoire: bool = True) -> tuple[str, str]:
    """Numéro burkinabè (8 chiffres, avec ou sans +226 / 00226) ou international (+ indicatif). Renvoie (numéro formaté, erreur)."""
    brut = str(tel or "").strip()
    if not brut:
        return "", "Le numéro de téléphone est obligatoire." if obligatoire else ""
    if not re.fullmatch(r"\+?[\d\s().\-]+", brut):
        return "", "Le téléphone ne doit contenir que des chiffres (espaces, tirets et « + » au début admis)."
    chiffres = re.sub(r"\D", "", brut)
    if brut.startswith("+"):
        intl = chiffres
    elif chiffres.startswith("00"):
        intl = chiffres[2:]
    elif len(chiffres) == 8:
        intl = INDICATIF_PAYS + chiffres
    else:
        return "", ("Numéro invalide : un numéro du Burkina compte 8 chiffres (ex. 70 12 34 56). "
                    "Pour un numéro étranger, commencez par « + » et l'indicatif du pays.")
    if intl.startswith(INDICATIF_PAYS):
        local = intl[len(INDICATIF_PAYS):]
        if len(local) != 8:
            return "", "Numéro invalide : après +226, il faut exactement 8 chiffres."
        if local[0] not in "024567" or len(set(local)) == 1:
            return "", "Numéro invalide : ce numéro n'existe pas au Burkina Faso."
        return f"+{INDICATIF_PAYS} {local[0:2]} {local[2:4]} {local[4:6]} {local[6:8]}", ""
    if not (8 <= len(intl) <= 15) or intl[0] == "0" or len(set(intl)) == 1:
        return "", "Numéro international invalide : « + », l'indicatif du pays puis le numéro (8 à 15 chiffres au total)."
    return "+" + intl, ""


def verifier_email(mail: str, obligatoire: bool = False) -> tuple[str, str]:
    mail = str(mail or "").strip().lower()
    if not mail:
        return "", "L'adresse e-mail est obligatoire." if obligatoire else ""
    message = "Adresse e-mail invalide (exemple : nom@domaine.com)."
    if len(mail) > 254 or mail.count("@") != 1 or re.search(r"\s", mail):
        return "", message
    local, domaine = mail.split("@")
    if (not local or len(local) > 64 or not re.match(r"[a-z0-9_]", local) or local[-1] == "." or ".." in local
            or not re.fullmatch(r"[a-z0-9!#$%&'*+/=?^_`{|}~.\-]+", local)):
        return "", message
    etiquettes = domaine.split(".")
    if len(etiquettes) < 2 or not all(re.fullmatch(r"[a-z0-9](?:[a-z0-9\-]{0,61}[a-z0-9])?", e) for e in etiquettes) \
            or not re.fullmatch(r"[a-z]{2,24}", etiquettes[-1]):
        return "", message
    return mail, ""


def verifier_ville(ville: str) -> tuple[str, str]:
    ville = espaces(ville)
    if not ville:
        return "", ""
    if len(ville) > 60:
        return "", "La ville / le quartier est trop long (60 caractères maximum)."
    if not any(c.isalpha() for c in ville) or not re.fullmatch(r"[\w][\w ,'’.\-/]*", ville):
        return "", "La ville / le quartier ne doit contenir que des lettres, chiffres, espaces et , ' . - / (avec au moins une lettre)."
    return ville, ""


def verifier_texte_libre(texte: str, libelle: str, maxi: int = 1000) -> tuple[str, str]:
    texte = nettoyer_saisie(texte, 100000)
    if not texte:
        return "", ""
    if len(texte) > maxi:
        return "", f"{libelle} est limité à {maxi} caractères ({len(texte)} saisis)."
    if sum(c.isalnum() for c in texte) < 3:
        return "", f"{libelle} doit contenir du texte lisible."
    return texte, ""


def verifier_identifiant(ident: str) -> tuple[str, str]:
    ident = str(ident or "").strip().lower()
    if not re.fullmatch(r"[a-z0-9][a-z0-9._@\-]{2,59}", ident):
        return "", "L'identifiant doit faire 3 à 60 caractères : lettres sans accent, chiffres, points, tirets, « _ » ou « @ »."
    return ident, ""


def verifier_mot_de_passe_fort(mdp: str, confirmation: str, *proches: str) -> str:
    """Au moins 8 caractères, une lettre et un chiffre, ni trivial ni calqué sur l'identifiant ou le nom."""
    if len(mdp) < 8 or len(mdp) > 100:
        return "Le mot de passe doit contenir entre 8 et 100 caractères."
    if not (any(c.isalpha() for c in mdp) and any(c.isdigit() for c in mdp)):
        return "Le mot de passe doit contenir au moins une lettre et un chiffre."
    bas = mdp.lower()
    if bas in MOTS_DE_PASSE_FAIBLES or len(set(bas)) < 3:
        return "Ce mot de passe est trop simple : choisissez-en un moins évident."
    if any(len(x) >= 4 and (x.lower() in bas or bas in x.lower()) for x in proches if x):
        return "Le mot de passe ne doit pas contenir votre nom ou votre adresse e-mail."
    if mdp != confirmation:
        return "Les deux mots de passe ne sont pas identiques."
    return ""


def controler_client(v: dict, data: dict, ident_exclu: str = "", telephone_obligatoire: bool = True) -> tuple[dict, str]:
    """Valide et normalise une fiche client (nom, type, téléphone, e-mail, ville, message, notes). Renvoie (valeurs propres, erreur)."""
    propre = dict(v)
    if v.get("type") not in TYPES_CLIENT:
        return propre, "Le type de client choisi n'est pas valide."
    for champ, fonction in (("nom", lambda x: verifier_nom(x, v["type"], "Le nom")),
                            ("telephone", lambda x: verifier_telephone(x, telephone_obligatoire)),
                            ("email", verifier_email), ("ville", verifier_ville),
                            ("message", lambda x: verifier_texte_libre(x, "Le message")),
                            ("notes", lambda x: verifier_texte_libre(x, "Les notes"))):
        if champ in v:
            propre[champ], erreur = fonction(v[champ])
            if erreur:
                return propre, erreur
    if propre.get("telephone"):
        autres = data["clients"][data["clients"]["id"] != ident_exclu]
        if chiffres_tel(propre["telephone"]) in {chiffres_tel(t) for t in autres["telephone"] if t}:
            return propre, "Ce numéro de téléphone est déjà enregistré pour un autre client."
    return propre, ""


def controler_contact(tel: str, mail: str, tel_obligatoire: bool = False) -> tuple[str, str, str]:
    """Téléphone et e-mail facultatifs (fournisseurs, équipe) : renvoie (téléphone, e-mail, erreur)."""
    t, e1 = verifier_telephone(tel, tel_obligatoire)
    m, e2 = verifier_email(mail)
    return t, m, e1 or e2


def chiffres_tel(tel: str) -> str:
    c = re.sub(r"\D", "", tel)
    return c[len(INDICATIF_PAYS):] if c.startswith(INDICATIF_PAYS) and len(c) > 8 else c


def ligne_compte(users: pd.DataFrame, ident: str) -> dict | None:
    r = users[users["identifiant"] == ident]
    return r.iloc[0].to_dict() if len(r) else None


def demarrer_etape(ident: str, etape: str, **extra) -> None:
    st.session_state["auth_attente"] = {"identifiant": ident, "etape": etape, "debut": time.time(), **extra}


MESSAGES_ENVOI = {"smtp": "L'envoi d'e-mails n'est pas configuré : contactez le cabinet.",
                  "limite": "Trop de demandes de code : patientez une heure avant d'en redemander.",
                  "envoi": "Le code n'a pas pu être envoyé. Réessayez dans quelques minutes.",
                  "sans_adresse": "Aucune adresse e-mail n'est enregistrée sur ce compte : contactez un administrateur."}


def poursuivre_connexion(ligne: dict) -> None:
    """Après le mot de passe : e-mail à vérifier, puis authentification multifacteur si le rôle l'exige, puis ouverture de session."""
    ident = ligne["identifiant"]
    if ligne.get("email_verifie") == "non" and config_securite()["verification_email"]:
        demarrer_etape(ident, "verification")
        raison = envoyer_code(ligne, "verification")
        st.session_state["info_etape"] = MESSAGES_ENVOI.get(raison, "")
    elif mfa_requis(ligne):
        if ligne.get("mfa_actif") == "oui":
            demarrer_etape(ident, "mfa_verif")
        else:
            demarrer_etape(ident, "mfa_inscription", secret=nouveau_secret_totp())
    else:
        finaliser_connexion(ligne)
    st.rerun()


def ecran_verification(users: pd.DataFrame) -> None:
    a = st.session_state["auth_attente"]
    ligne = ligne_compte(users, a["identifiant"])
    if not ligne:
        st.session_state.pop("auth_attente", None)
        st.rerun()
    st.subheader("Vérifiez votre adresse e-mail")
    st.write(f"Un code à 6 chiffres a été envoyé à **{masquer_email(adresse_du_compte(ligne))}** (valable {DUREE_JETON_MIN} minutes).")
    if st.session_state.get("info_etape"):
        st.warning(st.session_state["info_etape"])
    with st.form("verif_code"):
        code = st.text_input("Code reçu par e-mail", max_chars=10)
        envoi = st.form_submit_button("Valider", type="primary")
    if envoi:
        ok, msg = consommer_jeton(a["identifiant"], "verification", code)
        if not ok:
            time.sleep(0.8)
            st.error(msg)
        else:
            modifier(lambda d: (maj(d, "utilisateurs", ligne["id"], {"email_verifie": "oui"}), ["utilisateurs"])[1],
                     action="Adresse e-mail vérifiée", ignorer_droits=True, permission="compte.verification")
            st.session_state.pop("info_etape", None)
            poursuivre_connexion({**ligne, "email_verifie": "oui"})
    a1, a2 = st.columns(2)
    if a1.button("Renvoyer un code", **PLEINE_LARGEUR):
        raison = envoyer_code(ligne, "verification")
        st.session_state["info_etape"] = MESSAGES_ENVOI.get(raison, "")
        if not raison:
            st.success("Un nouveau code vient d'être envoyé.")
        elif st.session_state["info_etape"]:
            st.warning(st.session_state["info_etape"])
    if a2.button("Annuler", **PLEINE_LARGEUR, key="verif_annuler"):
        st.session_state.pop("auth_attente", None)
        st.rerun()


def image_qr(contenu: str) -> bytes | None:
    try:
        import qrcode  # facultatif : sans lui, la clé de configuration reste utilisable à la main
        tampon = io.BytesIO()
        qrcode.make(contenu).save(tampon, format="PNG")
        return tampon.getvalue()
    except Exception:
        return None


def formulaire_activation_mfa(ident: str, secret: str, cle_form: str) -> list[str]:
    """Affiche la clé / le QR et confirme par un premier code. Renvoie les codes de secours si l'activation réussit."""
    st.markdown("1. Installez une application d'authentification (Google Authenticator, Microsoft Authenticator, Aegis…).  \n"
                "2. Ajoutez un compte avec la clé ci-dessous ou le QR code.  \n3. Saisissez le code à 6 chiffres affiché.")
    png = image_qr(uri_totp(secret, ident))
    if png:
        st.image(png, width=200)
    st.code(secret, language=None)
    with st.form(cle_form):
        code = st.text_input("Code à 6 chiffres", max_chars=8)
        valide = st.form_submit_button("Activer", type="primary")
    if valide:
        ok, codes = activer_mfa(ident, secret, code)
        if ok:
            return codes
        st.error("Code incorrect ou compte verrouillé. Vérifiez l'heure de votre téléphone puis réessayez.")
    return []


def afficher_codes_secours(codes: list[str]) -> None:
    st.success("Double authentification activée.")
    st.warning("Notez ces codes de secours en lieu sûr : chacun ne sert qu'une fois si vous perdez votre téléphone. Ils ne seront plus affichés.")
    st.code("\n".join(codes), language=None)
    st.download_button("Télécharger les codes", "\n".join(codes), "codes_secours_pilot_cabinet.txt", key="dl_codes_secours")


def ecran_mfa_inscription(users: pd.DataFrame) -> None:
    a = st.session_state["auth_attente"]
    st.subheader("Activez la double authentification")
    st.write("Ce rôle exige une seconde étape de connexion : un code temporaire généré par votre téléphone.")
    codes = formulaire_activation_mfa(a["identifiant"], a["secret"], "mfa_inscription")
    if codes:
        a.update(etape="mfa_codes", codes=codes)
        st.rerun()
    if st.button("Annuler", key="mfa_ins_annuler"):
        st.session_state.pop("auth_attente", None)
        st.rerun()


def ecran_mfa_codes(users: pd.DataFrame) -> None:
    a = st.session_state["auth_attente"]
    afficher_codes_secours(a["codes"])
    if st.button("J'ai noté mes codes : continuer", type="primary"):
        ligne = ligne_compte(users, a["identifiant"])
        finaliser_connexion(ligne)
        st.rerun()


def ecran_mfa_verification(users: pd.DataFrame) -> None:
    a = st.session_state["auth_attente"]
    st.subheader("Double authentification")
    st.write("Saisissez le code à 6 chiffres de votre application, ou un code de secours.")
    with st.form("mfa_verif"):
        code = st.text_input("Code", max_chars=12)
        valide = st.form_submit_button("Valider", type="primary")
    if valide:
        ok, msg = verifier_mfa(a["identifiant"], code)
        if ok:
            finaliser_connexion(ligne_compte(users, a["identifiant"]))
            st.rerun()
        st.error(msg or "Code incorrect.")
    if st.button("Annuler", key="mfa_annuler"):
        st.session_state.pop("auth_attente", None)
        st.rerun()


def ecran_premier_admin() -> None:
    st.info("Premier lancement : créez le compte administrateur du cabinet.")
    with st.form("premier_admin"):
        nom = st.text_input("Nom complet")
        ident = st.text_input("Identifiant de connexion")
        mail = st.text_input("Adresse e-mail (recommandée : récupération du mot de passe)")
        mdp = st.text_input("Mot de passe (8 caractères minimum)", type="password")
        mdp2 = st.text_input("Confirmer le mot de passe", type="password")
        valide = st.form_submit_button("Créer le compte", type="primary")
    if valide:
        nom_p, e_nom = verifier_nom(nom, "Particulier", "Le nom")
        ident_p, e_id = verifier_identifiant(ident)
        mail_p, e_mail = verifier_email(mail, obligatoire=False)
        erreur = verifier_mot_de_passe_fort(mdp, mdp2, ident_p, nom_p)
        if e_nom or e_id or e_mail:
            st.error(e_nom or e_id or e_mail)
        elif erreur:
            st.error(erreur)
        else:
            res: dict = {}

            def creer(d):
                if not d["utilisateurs"].empty:  # un administrateur existe déjà : on ne crée rien (course entre deux sessions)
                    return []
                res["id"] = ajouter(d, "utilisateurs", "US", {"nom": nom_p, "identifiant": ident_p, "role": "Administrateur", "mot_de_passe": hacher(mdp),
                                                              "actif": "oui", "email": mail_p, "email_verifie": "oui", "consentement_le": maintenant_iso()})
                return ["utilisateurs"]
            modifier(creer, action="Création du compte administrateur", ignorer_droits=True, permission="compte.premier_admin")
            if not res:
                st.error("Un compte administrateur existe déjà.")
                st.rerun()
            poursuivre_connexion({"id": res["id"], "nom": nom_p, "identifiant": ident_p, "role": "Administrateur", "email": mail_p,
                                  "email_verifie": "oui", "mfa_actif": "", "session_v": 0})


def trouver_compte(users: pd.DataFrame, saisie: str) -> dict | None:
    x = cle_ident(saisie)
    r = users[(users["identifiant"] == x) | ((users["email"] == x) & (x != ""))] if x else users.iloc[0:0]
    return r.iloc[0].to_dict() if len(r) == 1 else None


def formulaire_oubli(users: pd.DataFrame) -> None:
    if not config_smtp():
        st.info("La réinitialisation par e-mail n'est pas disponible. Demandez à un administrateur du cabinet de réinitialiser votre mot de passe.")
        return
    st.caption("Étape 1 : recevez un code par e-mail. Étape 2 : saisissez-le avec votre nouveau mot de passe.")
    with st.form("oubli_demande"):
        saisie = st.text_input("Identifiant ou adresse e-mail du compte", max_chars=120)
        demander = st.form_submit_button("Recevoir un code")
    if demander:
        compte = trouver_compte(users, saisie)
        if compte and compte["actif"] == "oui":
            envoyer_code(compte, "reinitialisation")
        time.sleep(1.0)
        st.success("Si un compte correspond à cette saisie et possède une adresse e-mail, un code vient d'être envoyé. Il est valable "
                   f"{DUREE_JETON_MIN} minutes.")
    with st.form("oubli_valider"):
        saisie2 = st.text_input("Identifiant ou adresse e-mail", max_chars=120, key="oubli_id2")
        code = st.text_input("Code reçu", max_chars=10)
        mdp = st.text_input("Nouveau mot de passe", type="password", max_chars=100)
        mdp2 = st.text_input("Confirmer le nouveau mot de passe", type="password", max_chars=100)
        valider = st.form_submit_button("Changer le mot de passe", type="primary")
    if valider:
        compte = trouver_compte(users, saisie2)
        ident = compte["identifiant"] if compte else cle_ident(saisie2)
        erreur = verifier_mot_de_passe_fort(mdp, mdp2, ident, compte["nom"] if compte else "")
        if erreur:
            st.error(erreur)
        else:
            ok, msg = consommer_jeton(ident, "reinitialisation", code)
            if not (ok and compte):
                time.sleep(0.8)
                st.error(msg or "Code invalide ou expiré.")
            else:
                def op(d):
                    reviser_session(d, compte["id"])
                    maj(d, "utilisateurs", compte["id"], {"mot_de_passe": hacher(mdp)})
                    noter(d, ident, True, "réinitialisation")  # lève un éventuel verrouillage
                    ajouter(d, "journal", "JN", {"date_heure": maintenant_iso(), "utilisateur": compte["nom"], "action": "Mot de passe réinitialisé par e-mail"})
                    return ["utilisateurs", "connexions", "journal"]
                modifier(op, ignorer_droits=True, permission="compte.reinitialisation", journaliser=False)
                prevenir_changement_mdp(compte)
                st.session_state["message_portail"] = "Mot de passe modifié. Vous pouvez vous connecter."
                st.rerun()


def formulaire_inscription_client(users: pd.DataFrame) -> None:
    """Création d'un compte client (rôle « Client ») avec vérification de l'adresse e-mail avant tout accès."""
    cfg = config_securite()
    if cfg["verification_email"] and not config_smtp():
        st.warning("La création de compte en ligne est momentanément indisponible. Contactez directement le cabinet.")
        return
    st.caption("Créez votre compte pour nous transmettre vos coordonnées et votre besoin. Un code de vérification sera envoyé à votre adresse e-mail. "
               "Vous pourrez ensuite consulter, modifier ou supprimer vos données à tout moment.")
    with st.form("inscription_client"):
        nom = st.text_input("Nom complet *", max_chars=80)
        mail = st.text_input("Adresse e-mail * (elle servira d'identifiant)", max_chars=120)
        mdp = st.text_input("Mot de passe * (8 caractères minimum)", type="password", max_chars=100)
        mdp2 = st.text_input("Confirmer le mot de passe *", type="password", max_chars=100)
        accord = st.checkbox("J'accepte que le cabinet conserve mes coordonnées pour traiter ma demande et me recontacter. "
                             "Je peux les consulter, les corriger ou les faire effacer à tout moment.")
        valide = st.form_submit_button("Créer mon compte", type="primary")
    if valide:
        nom_net, e_nom = verifier_nom(nom, "Particulier", "Votre nom")
        ident, e_mail = verifier_email(mail, obligatoire=True)
        erreur = verifier_mot_de_passe_fort(mdp, mdp2, (ident or "").split("@")[0], nom_net)
        if st.session_state.get("inscriptions", 0) >= 3:
            st.error("Trop de créations de compte depuis cette session. Contactez-nous directement.")
        elif e_nom or e_mail:
            st.error(e_nom or e_mail)
        elif erreur:
            st.error(erreur)
        elif not accord:
            st.error("Veuillez accepter la conservation de vos coordonnées pour continuer.")
        else:
            st.session_state["inscriptions"] = st.session_state.get("inscriptions", 0) + 1
            existant = ligne_compte(users, ident)
            res: dict = {}
            if existant and existant["email_verifie"] != "non":
                time.sleep(0.8)  # compte actif : même réponse qu'une création, rien n'est modifié et rien n'est révélé
                if cfg["verification_email"] and config_smtp():
                    envoyer_email(f"{CABINET['nom']} : compte existant",
                                  "Une création de compte a été demandée avec cette adresse, mais un compte existe déjà. "
                                  "Connectez-vous, ou utilisez « Mot de passe oublié ». Si ce n'est pas vous, ignorez ce message.", destinataire=ident)
                demarrer_etape(ident, "verification")
                st.session_state["info_etape"] = ""
                st.rerun()

            def creer(d):
                u = d["utilisateurs"]
                autre = u[(u["identifiant"] == ident)]
                valeurs = {"nom": nom_net, "identifiant": ident, "role": "Client", "mot_de_passe": hacher(mdp), "actif": "oui", "email": ident,
                           "email_verifie": "non" if cfg["verification_email"] else "oui", "consentement_le": maintenant_iso()}
                if len(autre):
                    if autre.iloc[0]["email_verifie"] != "non" or autre.iloc[0]["role"] != "Client":
                        return []  # un compte actif est apparu entre-temps : on ne l'écrase jamais
                    maj(d, "utilisateurs", autre.iloc[0]["id"], valeurs)  # compte jamais vérifié : le vrai propriétaire de l'adresse reprend la main
                else:
                    ajouter(d, "utilisateurs", "US", valeurs)
                res["ok"] = True
                return ["utilisateurs"]
            modifier(creer, action="Création d'un compte client", ignorer_droits=True, permission="compte.inscription")
            if not res:
                st.error("Création impossible. Utilisez l'onglet « Connexion ».")
                return
            st.session_state["bienvenue_client"] = True
            ligne = ligne_compte(charger()["utilisateurs"], ident)
            poursuivre_connexion(ligne)


def client_du_compte(data: dict) -> dict | None:
    """Fiche client rattachée au compte connecté (jamais celle d'un autre)."""
    moi = utilisateur_courant()
    if est_demo():
        cid = st.session_state.get("demo_client_id", "")
    else:
        u = data["utilisateurs"]
        u = u[(u["identifiant"] == moi["identifiant"]) & (u["role"] == "Client")]
        cid = u.iloc[0]["client_id"] if len(u) else ""
    if not cid:
        return None
    c = data["clients"][data["clients"]["id"] == cid]
    return c.iloc[0].to_dict() if len(c) else None


def message_wa_client(nom: str = "") -> str:
    return f"Bonjour {CABINET['nom']}, je suis {nom or 'un client'} et je vous ai laissé mes coordonnées sur votre plateforme."


# =============================================================================
# 13 bis. PORTAIL CLIENT : accès strictement limité aux données du client connecté
# =============================================================================
def clore_decisions(d: dict, devis_id: str) -> bool:
    dec = d["decisions_devis"]
    m = (dec["devis_id"] == devis_id) & (dec["statut"] == "À traiter")
    if not m.any():
        return False
    d["decisions_devis"] = dec.assign(statut=np.where(m, "Traitée", dec["statut"]))
    return True


def prevenir_cabinet(sujet: str, champs: list) -> None:
    """E-mail court au cabinet (sans effet en démonstration)."""
    if est_demo():
        return
    texte = sujet + "\n\n" + "\n".join(f"{k} : {v}" for k, v in champs)
    lignes = "".join(f'<tr><td style="padding:6px 12px;color:#667">{html.escape(str(k))}</td><td style="padding:6px 12px"><b>{html.escape(str(v))}</b></td></tr>' for k, v in champs)
    envoyer_email(sujet, texte, f'<div style="font-family:Arial,sans-serif;max-width:560px"><h3>{html.escape(sujet)}</h3><table>{lignes}</table></div>')


def proprietaire(d: dict, cid: str) -> bool:
    """Vrai si le compte connecté est bien le propriétaire du dossier `cid` (toujours revérifié sur les données fraîches)."""
    if est_demo():
        return True
    me = client_du_compte(d)
    return bool(me) and me["id"] == cid


COLS_DEVIS_CLIENT = ["id", "client_id", "date_devis", "objet", "type_projet", "tva_pct", "prix_ht", "prix_ttc", "statut", "date_decision", "nature", "conditions_paiement"]


def perimetre_client(data: dict, cid: str) -> dict:
    """Seules données visibles par un client : les siennes, sans aucun coût interne ni donnée d'un autre client."""
    def vide(t, cols):
        return pd.DataFrame(columns=cols)
    out = {"client": None}
    if not cid:
        return out
    c = data["clients"][data["clients"]["id"] == cid]
    if c.empty:
        return out
    out["client"] = c.iloc[0].to_dict()
    dv = data["devis"][data["devis"]["client_id"] == cid][COLS_DEVIS_CLIENT].copy()
    ids = set(dv["id"])
    out["devis"] = dv
    # lignes d'honoraires au prix client (jamais le coût interne)
    out["lignes_honoraires"] = {}
    for _, dvf in data["devis"][data["devis"]["id"].isin(ids)].iterrows():
        if nature_du_devis(dvf) == "Études":
            out["lignes_honoraires"][dvf["id"]] = lignes_client_honoraires(honoraires_devis(data, dvf["id"]), dvf)
    ch = data["chantiers"][data["chantiers"]["devis_id"].isin(ids)][["id", "devis_id", "nom", "localisation", "responsable", "date_debut", "date_fin_prevue", "date_fin_reelle", "avancement"]].copy()
    cids = set(ch["id"])
    out["chantiers"] = ch
    out["echeances"] = data["echeances"][data["echeances"]["devis_id"].isin(ids)][["id", "devis_id", "libelle", "montant", "date_echeance"]].copy()
    out["paiements"] = data["paiements"][data["paiements"]["devis_id"].isin(ids)][["id", "devis_id", "date_paiement", "montant", "mode", "reference", "facture_id"]].copy()
    sf = situation_factures(data)
    sf = sf[sf["devis_id"].isin(ids) & (sf["statut"] != "Annulée")]
    out["factures"] = sf[["id", "devis_id", "numero", "type", "date_emission", "date_echeance", "montant_ht", "tva_pct", "montant_ttc", "statut", "paye", "reste", "statut_paiement"]].assign(notes="")
    doc = data["documents"]
    out["documents"] = doc[doc["chantier_id"].isin(cids) & (doc["visible_client"] == "oui")][["id", "chantier_id", "titre", "categorie", "date", "fichier", "taille"]].copy()
    out["phases"] = data["phases"][data["phases"]["chantier_id"].isin(cids)][["id", "chantier_id", "phase", "ordre", "date_debut", "date_fin_prevue", "date_fin_reelle", "avancement", "statut"]].copy()
    out["jalons"] = data["jalons"][data["jalons"]["chantier_id"].isin(cids)][["id", "chantier_id", "libelle", "date_prevue", "date_reelle", "statut"]].copy()
    out["avancements"] = data["avancements"][data["avancements"]["chantier_id"].isin(cids)][["id", "chantier_id", "date", "avancement"]].copy()
    out["demandes"] = data["demandes_info"][data["demandes_info"]["client_id"] == cid].copy()
    out["decisions"] = data["decisions_devis"][data["decisions_devis"]["client_id"] == cid].copy()
    return out


def statut_echeances(p: dict) -> pd.DataFrame:
    """Chaque échéance du client : soldée, partielle, en retard ou à venir (les paiements couvrent les plus anciennes d'abord)."""
    auj = pd.Timestamp(date.today())
    lignes = []
    for did, ech in p["echeances"].groupby("devis_id"):
        regle = float(p["paiements"][p["paiements"]["devis_id"] == did]["montant"].sum())
        for _, e in ech.sort_values("date_echeance").iterrows():
            couvert = min(regle, float(e["montant"]))
            regle -= couvert
            reste = float(e["montant"]) - couvert
            etat = "Soldée" if reste <= 0.5 else ("En retard" if e["date_echeance"] < auj else ("Partielle" if couvert > 0.5 else "À venir"))
            lignes.append({"devis_id": did, "libelle": e["libelle"], "date_echeance": e["date_echeance"], "montant": float(e["montant"]), "paye": couvert, "reste": max(reste, 0.0), "etat": etat})
    return pd.DataFrame(lignes, columns=["devis_id", "libelle", "date_echeance", "montant", "paye", "reste", "etat"])


def evenements_client(p: dict) -> pd.DataFrame:
    """Fil de notifications : avancements, factures, paiements, jalons, documents et réponses du cabinet."""
    ev = []
    noms = p["chantiers"].set_index("id")["nom"] if len(p["chantiers"]) else pd.Series(dtype=str)
    for _, a in p["avancements"].iterrows():
        ev.append((a["date"], "🏗️", f"Avancement de « {noms.get(a['chantier_id'], 'votre projet')} » : {a['avancement']:.0f} %"))
    for _, f in p["factures"].iterrows():
        ev.append((f["date_emission"], "🧾", f"Nouvelle facture {f['numero']} de {fcfa(f['montant_ttc'])} (à payer avant le {f['date_echeance']:%d/%m/%Y})"))
    for _, x in p["paiements"].iterrows():
        ev.append((x["date_paiement"], "💳", f"Paiement de {fcfa(x['montant'])} reçu : merci !"))
    for _, j in p["jalons"][p["jalons"]["date_reelle"].notna()].iterrows():
        ev.append((j["date_reelle"], "🎯", f"Étape atteinte : {j['libelle']}"))
    for _, dc in p["documents"].iterrows():
        ev.append((dc["date"], "📁", f"Nouveau document disponible : {dc['titre']}"))
    for _, r in p["demandes"][p["demandes"]["date_reponse"].notna()].iterrows():
        ev.append((r["date_reponse"], "✉️", f"Réponse à votre demande « {r['sujet']} »"))
    out = pd.DataFrame(ev, columns=["date", "icone", "texte"])
    out = out[out["date"].notna()]
    return out.sort_values("date", ascending=False).reset_index(drop=True)


def enregistrer_decision(d: dict, cid: str, devis_id: str, decision: str, motif: str, commentaire: str) -> str:
    if not proprietaire(d, cid):
        return "Accès refusé."
    dv = d["devis"].set_index("id")
    if devis_id not in dv.index or dv.at[devis_id, "client_id"] != cid:
        return "Devis introuvable."
    if dv.at[devis_id, "statut"] != "En attente":
        return "Ce devis a déjà été traité."
    dec = d["decisions_devis"]
    if ((dec["devis_id"] == devis_id) & (dec["statut"] == "À traiter")).any():
        return "Votre acceptation est déjà en cours de traitement par le cabinet."
    if decision == "Refusé":
        if motif not in MOTIFS_REFUS:
            return "Choisissez un motif."
        maj(d, "devis", devis_id, {"statut": "Refusé", "date_decision": date.today(), "motif_refus": motif})
        ajouter(d, "decisions_devis", "DD", {"devis_id": devis_id, "client_id": cid, "date": date.today(), "decision": "Refusé", "motif": motif,
                                             "commentaire": commentaire, "statut": "Traitée"})
        return ""
    if decision != "Accepté":
        return "Décision inconnue."
    ajouter(d, "decisions_devis", "DD", {"devis_id": devis_id, "client_id": cid, "date": date.today(), "decision": "Accepté", "motif": "",
                                         "commentaire": commentaire, "statut": "À traiter"})
    return ""


def enregistrer_demande_info(d: dict, cid: str, devis_id: str, sujet: str, message: str) -> str:
    if not proprietaire(d, cid):
        return "Accès refusé."
    if devis_id and not ((d["devis"]["id"] == devis_id) & (d["devis"]["client_id"] == cid)).any():
        return "Dossier introuvable."
    ouvertes = d["demandes_info"][(d["demandes_info"]["client_id"] == cid) & d["demandes_info"]["statut"].isin(["Nouvelle", "En cours"])]
    if len(ouvertes) >= 5:
        return "Vous avez déjà 5 demandes en attente : attendez la réponse du cabinet avant d'en envoyer d'autres."
    ajouter(d, "demandes_info", "DI", {"client_id": cid, "devis_id": devis_id, "date": date.today(), "sujet": sujet, "message": message, "statut": "Nouvelle"})
    return ""


def page_portail() -> None:
    data = charger()
    moi = utilisateur_courant()
    if moi["role"] != "Client":
        st.warning("Cette page est réservée aux clients.")
        return
    c = client_du_compte(data)
    cid = c["id"] if c else ""
    exemple = False
    if est_demo():
        p0 = perimetre_client(data, cid)
        if not cid or p0.get("devis") is None or p0["devis"].empty:
            if st.toggle("Afficher l'exemple d'un dossier client avec projets (démo)", value=True, key="demo_portail_exemple"):
                signes = data["devis"][data["devis"]["statut"] == "Validé"]
                signes = signes[signes["client_id"].isin(set(data["demandes_info"]["client_id"]))]
                if len(signes):
                    cid, exemple = signes.iloc[0]["client_id"], True
    p = perimetre_client(data, cid)
    numero_wa = CABINET["whatsapp"] or CABINET["telephone"]
    tete, bouton = st.columns([3, 1.3], vertical_alignment="center")
    tete.markdown(f"## 🏠 Mon portail\n{html.escape(CABINET['nom'])}")
    lien = lien_whatsapp(numero_wa, message_wa_client(moi["nom"]))
    if lien:
        bouton.link_button("💬 Nous écrire sur WhatsApp", lien, **PLEINE_LARGEUR)
    if p["client"] is None:
        st.info("Renseignez d'abord vos coordonnées dans « Espace client » : votre dossier apparaîtra ici.")
        return
    if est_demo():
        st.info("Mode démonstration : aperçu du portail. Rien n'est enregistré et aucun e-mail n'est envoyé.")
    nom_aff = html.escape(p["client"]["nom"].split()[0] if p["client"]["nom"] else "")
    st.markdown(f"Bonjour **{nom_aff}**, retrouvez ici l'avancement de vos projets, vos factures et vos documents.")
    if p["devis"].empty:
        st.info("Aucun devis pour le moment : notre équipe vous recontactera très prochainement.")

    ev = evenements_client(p)
    cle_lu = f"lu_{cid}"
    lu = data["parametres"].set_index("id")["valeur"].get(cle_lu, "") if len(data["parametres"]) else ""
    lu = pd.to_datetime(lu, errors="coerce")
    nouveaux = int((ev["date"] > lu).sum()) if len(ev) and pd.notna(lu) else len(ev)
    onglets = st.tabs([f"🔔 Accueil{f' ({nouveaux})' if nouveaux else ''}", "📄 Mes devis", "🧾 Factures", "💳 Échéances et paiements", "🏗️ Avancement", "📁 Documents", "✉️ Mes demandes"])
    t_acc, t_dev, t_fac, t_pai, t_av, t_doc, t_dem = onglets
    auj = pd.Timestamp(date.today())
    sech = statut_echeances(p)

    with t_acc:
        k = st.columns(4)
        en_cours = p["chantiers"][p["chantiers"]["avancement"] < 100]
        with k[0]:
            carte_kpi("🏗️", BLEU, "Projets en cours", str(len(en_cours)), f'<span class="kpi-sous">{len(p["chantiers"])} projet(s) au total</span>')
        with k[1]:
            carte_kpi("📈", AQUA, "Avancement moyen", f'{p["chantiers"]["avancement"].mean():.0f} %' if len(p["chantiers"]) else "-")
        with k[2]:
            carte_kpi("🧾", JAUNE, "Reste à payer (factures)", court(p["factures"]["reste"].sum()), "", None, DEVISE)
        prochaines = sech[sech["etat"].isin(["À venir", "Partielle", "En retard"])].sort_values("date_echeance")
        with k[3]:
            carte_kpi("📅", VIOLET, "Prochaine échéance", f"{prochaines.iloc[0]['date_echeance']:%d/%m/%Y}" if len(prochaines) else "-",
                      f'<span class="kpi-sous">{fcfa(prochaines.iloc[0]["reste"])}</span>' if len(prochaines) else "")
        st.markdown("**Dernières nouvelles**")
        if ev.empty:
            st.caption("Aucune nouvelle pour le moment.")
        for _, e in ev.head(15).iterrows():
            nouveau = pd.isna(lu) or e["date"] > lu
            st.markdown(f"{e['icone']} {e['date']:%d/%m/%Y} · {html.escape(e['texte'])}" + (" 🆕" if nouveau else ""))
        if nouveaux and st.button("Marquer comme lues", key=cle("portail_lu")):
            valeur = f"{date.today():%Y-%m-%d}"
            def marquer_lu(d):
                if not proprietaire(d, cid):
                    return "Accès refusé."
                if cle_lu in set(d["parametres"]["id"]):
                    maj(d, "parametres", cle_lu, {"valeur": valeur})
                else:
                    ajouter(d, "parametres", "PR", {"id": cle_lu, "valeur": valeur})
                return ""
            executer(marquer_lu, "Notifications lues", "Notifications marquées comme lues.", ["parametres"], ignorer_droits=True, permission="portail.notifications")

    with t_dev:
        dv = p["devis"]
        if dv.empty:
            st.caption("Aucun devis.")
        else:
            tableau(dv.sort_values("date_devis", ascending=False), montants=("prix_ht", "prix_ttc"), dates=("date_devis",), id="N°", date_devis="Date", objet="Objet",
                    type_projet="Type", prix_ht="Prix HT", prix_ttc="Prix TTC", statut="Statut")
            md_dev = dv.set_index("id")
            did = st.selectbox("Devis", list(md_dev.index), key=cle("portail_dev"), format_func=lambda i: f"{i} | {md_dev.at[i, 'objet']} | {fcfa(md_dev.at[i, 'prix_ttc'])} | {md_dev.at[i, 'statut']}")
            row = md_dev.loc[did].copy()
            row["id"] = did
            st.download_button("Télécharger le devis (PDF)", pdf_devis(row, pd.Series(p["client"]), p["lignes_honoraires"].get(did)), f"{did}.pdf", "application/pdf", key=cle(f"portail_pdf_{did}"))
            dec = p["decisions"][(p["decisions"]["devis_id"] == did)]
            if row["statut"] == "En attente":
                if len(dec[dec["statut"] == "À traiter"]):
                    st.success("Vous avez accepté ce devis. Le cabinet confirme le contrat et vous contacte très prochainement.")
                else:
                    st.markdown("**Votre décision**")
                    choix = st.radio("Que souhaitez-vous faire ?", ["Accepter ce devis", "Refuser ce devis"], key=cle(f"portail_dec_{did}"), horizontal=True)
                    comment = st.text_input("Commentaire (facultatif)", max_chars=300, key=cle(f"portail_com_{did}"))
                    if choix.startswith("Accepter"):
                        ok = st.checkbox(f"Je confirme accepter ce devis de {fcfa(row['prix_ttc'])} TTC.", key=cle(f"portail_ok_{did}"))
                        if st.button("Envoyer mon acceptation", type="primary", disabled=not ok, key=cle(f"portail_acc_{did}")):
                            commentaire = nettoyer_saisie(espaces(comment), 300)
                            executer(lambda d: enregistrer_decision(d, cid, did, "Accepté", "", commentaire), f"Devis {did} accepté en ligne",
                                     "Merci ! Votre acceptation a été transmise au cabinet.", ["decisions_devis"], ignorer_droits=True, permission="portail.decider",
                                     apres=lambda: prevenir_cabinet(f"Devis {did} accepté en ligne", [("Client", p["client"]["nom"]), ("Devis", did), ("Montant TTC", fcfa(row["prix_ttc"])), ("Commentaire", commentaire or "-")]))
                    else:
                        motif = st.selectbox("Motif du refus", MOTIFS_REFUS, key=cle(f"portail_mot_{did}"))
                        ok = st.checkbox("Je confirme refuser ce devis.", key=cle(f"portail_okr_{did}"))
                        if st.button("Envoyer mon refus", disabled=not ok, key=cle(f"portail_ref_{did}")):
                            commentaire = nettoyer_saisie(espaces(comment), 300)
                            executer(lambda d: enregistrer_decision(d, cid, did, "Refusé", motif, commentaire), f"Devis {did} refusé en ligne",
                                     "Votre refus a été enregistré. Merci de votre réponse.", ["devis", "decisions_devis"], ignorer_droits=True, permission="portail.decider",
                                     apres=lambda: prevenir_cabinet(f"Devis {did} refusé en ligne", [("Client", p["client"]["nom"]), ("Devis", did), ("Motif", motif), ("Commentaire", commentaire or "-")]))
            elif len(dec):
                st.caption(f"Votre décision ({dec.iloc[0]['decision'].lower()}) a été enregistrée le {dec.iloc[0]['date']:%d/%m/%Y}.")

    with t_fac:
        f = p["factures"]
        if f.empty:
            st.caption("Aucune facture pour le moment.")
        else:
            tableau(f.sort_values("date_emission", ascending=False), montants=("montant_ttc", "paye", "reste"), dates=("date_emission", "date_echeance"), numero="Facture", type="Nature",
                    date_emission="Émise le", date_echeance="À payer avant", montant_ttc="Montant TTC", paye="Réglé", reste="Reste à payer", statut_paiement="Statut")
            mf = f.set_index("id")
            fid = st.selectbox("Facture", list(mf.index), key=cle("portail_fac"), format_func=lambda i: f"{mf.at[i, 'numero']} | {fcfa(mf.at[i, 'montant_ttc'])} | {mf.at[i, 'statut_paiement']}")
            fr_ = mf.loc[fid]
            dvr = p["devis"].set_index("id").loc[fr_["devis_id"]].copy()
            dvr["id"] = fr_["devis_id"]
            st.download_button("Télécharger la facture (PDF)", facture_pdf(fr_, dvr, pd.Series(p["client"])), f"{fr_['numero']}.pdf", "application/pdf", key=cle(f"portail_fpdf_{fid}"))

    with t_pai:
        st.markdown("**Échéances**")
        if sech.empty:
            st.caption("Aucune échéance.")
        else:
            tableau(sech.sort_values("date_echeance"), montants=("montant", "paye", "reste"), dates=("date_echeance",), devis_id="Devis", libelle="Échéance",
                    date_echeance="Date prévue", montant="Montant", paye="Réglé", reste="Reste", etat="État")
        st.markdown("**Historique des paiements**")
        pai = p["paiements"]
        if pai.empty:
            st.caption("Aucun paiement enregistré.")
        else:
            numeros = p["factures"].set_index("id")["numero"]
            pai = pai.assign(facture=pai["facture_id"].map(numeros).fillna(""))
            tableau(pai.sort_values("date_paiement", ascending=False), montants=("montant",), dates=("date_paiement",), date_paiement="Date", montant="Montant", mode="Mode",
                    reference="Référence", facture="Facture")
            st.metric("Total réglé", fcfa(pai["montant"].sum()))

    with t_av:
        if p["chantiers"].empty:
            st.caption("Votre projet apparaîtra ici dès le démarrage des travaux.")
        for _, ch in p["chantiers"].iterrows():
            with st.container(border=True):
                st.markdown(f"**{html.escape(ch['nom'])}**" + (f" · {html.escape(ch['localisation'])}" if ch["localisation"] else ""))
                st.progress(int(min(max(ch["avancement"], 0), 100)), text=f"Avancement : {ch['avancement']:.0f} %")
                retard = ch["avancement"] < 100 and pd.notna(ch["date_fin_prevue"]) and ch["date_fin_prevue"] < auj
                st.caption(f"Début : {ch['date_debut']:%d/%m/%Y} · Fin prévue : {ch['date_fin_prevue']:%d/%m/%Y}" + (" · ⚠️ le calendrier initial est dépassé" if retard else "")
                           + (f" · Responsable : {ch['responsable']}" if ch["responsable"] else ""))
                av = p["avancements"][p["avancements"]["chantier_id"] == ch["id"]].sort_values("date")
                if len(av) > 1:
                    fig = go.Figure(go.Scatter(x=av["date"], y=av["avancement"], mode="lines+markers", line=dict(color=BLEU, width=3)))
                    fig.update_yaxes(range=[0, 100])
                    graphique(fig, "Évolution de l'avancement (%)", 240, showlegend=False)
                ph = p["phases"][p["phases"]["chantier_id"] == ch["id"]].sort_values("ordre")
                if len(ph):
                    tableau(ph, pourcents=("avancement",), dates=("date_debut", "date_fin_prevue"), phase="Phase", date_debut="Début", date_fin_prevue="Fin prévue", avancement="Avancement", statut="Statut")
                jl = p["jalons"][p["jalons"]["chantier_id"] == ch["id"]].sort_values("date_prevue")
                if len(jl):
                    tableau(jl, dates=("date_prevue", "date_reelle"), libelle="Étape", date_prevue="Prévue le", date_reelle="Réalisée le", statut="Statut")

    with t_doc:
        doc = p["documents"]
        if doc.empty:
            st.caption("Aucun document partagé pour le moment.")
        else:
            tableau(doc.sort_values("date", ascending=False), dates=("date",), titre="Document", categorie="Catégorie", date="Date")
            md_doc = doc.set_index("id")
            did = st.selectbox("Document", list(md_doc.index), key=cle("portail_doc"), format_func=lambda i: f"{i} | {md_doc.at[i, 'titre']}")
            fichier = md_doc.at[did, "fichier"]
            chemin = dossier_documents() / Path(fichier).name if fichier else None
            if chemin and chemin.is_file():
                st.download_button("⬇️ Télécharger", chemin.read_bytes(), Path(fichier).name, key=cle(f"portail_dl_{did}"))
            else:
                st.info("Ce document n'est pas disponible au téléchargement pour le moment.")

    with t_dem:
        with st.form(cle("form_demande_info")):
            md_dem = p["devis"].set_index("id") if len(p["devis"]) else pd.DataFrame(columns=["objet"])
            dossier = st.selectbox("Dossier concerné", [""] + list(md_dem.index), format_func=lambda i: "Question générale" if i == "" else f"{i} | {md_dem.at[i, 'objet']}")
            sujet = st.text_input("Sujet *", max_chars=100)
            message = st.text_area("Votre question *", max_chars=1000, height=120)
            if st.form_submit_button("Envoyer", type="primary"):
                sujet_, e1 = verifier_texte_libre(sujet, "Le sujet", 100)
                message_, e2 = verifier_texte_libre(message, "Le message", 1000)
                if e1 or e2 or len(sujet_) < 3 or len(message_) < 10:
                    st.error(e1 or e2 or "Précisez le sujet (3 caractères minimum) et votre question (10 caractères minimum).")
                else:
                    executer(lambda d: enregistrer_demande_info(d, cid, dossier, sujet_, message_), "Demande d'information envoyée", "Merci ! Votre demande a été transmise : nous vous répondons rapidement.",
                             ["demandes_info"], ignorer_droits=True, permission="portail.demander",
                             apres=lambda: prevenir_cabinet("Nouvelle demande d'information client", [("Client", p["client"]["nom"]), ("Dossier", dossier or "général"), ("Sujet", sujet_), ("Message", message_)]))
        dm = p["demandes"].sort_values("date", ascending=False)
        for _, r in dm.iterrows():
            with st.container(border=True):
                st.markdown(f"**{html.escape(r['sujet'])}** · {r['date']:%d/%m/%Y} · _{r['statut']}_")
                st.text(r["message"])
                if r["reponse"]:
                    st.markdown(f"**Réponse du cabinet ({r['date_reponse']:%d/%m/%Y}) :**")
                    st.text(r["reponse"])


def onglet_demandes_portail(data: dict) -> None:
    """Côté cabinet : traiter les demandes d'information reçues via le portail client."""
    di = data["demandes_info"]
    if di.empty:
        st.info("Aucune demande d'information client.")
        return
    noms = data["clients"].set_index("id")["nom"]
    filtre = st.multiselect("Statut", STATUTS_DEMANDE_INFO, default=["Nouvelle", "En cours"], key=cle("di_filtre"))
    vue = di[di["statut"].isin(filtre)] if filtre else di
    vue = vue.assign(client=vue["client_id"].map(noms).fillna("?")).sort_values("date", ascending=False)
    tableau(vue, dates=("date",), id="N°", date="Date", client="Client", devis_id="Devis", sujet="Sujet", statut="Statut")
    if vue.empty:
        return
    m = vue.set_index("id")
    did = st.selectbox("Demande", list(m.index), key=cle("di_sel"), format_func=lambda i: f"{i} | {m.at[i, 'client']} | {m.at[i, 'sujet']}")
    r = m.loc[did]
    st.markdown(f"**Message de {html.escape(r['client'])} :**")
    st.text(r["message"])
    if not ecriture_autorisee(["demandes_info"]):
        st.caption("Lecture seule.")
        return
    with st.form(cle(f"form_di_{did}")):
        statut = st.selectbox("Statut", STATUTS_DEMANDE_INFO, index=STATUTS_DEMANDE_INFO.index(r["statut"]) if r["statut"] in STATUTS_DEMANDE_INFO else 0)
        reponse = st.text_area("Réponse au client", r["reponse"], max_chars=1000)
        if st.form_submit_button("Enregistrer", type="primary"):
            rep_, err = verifier_texte_libre(reponse, "La réponse", 1000)
            if err:
                st.error(err)
            elif statut == "Répondue" and not rep_:
                st.error("Saisissez la réponse avant de passer la demande à « Répondue ».")
            else:
                modifier(lambda d: maj(d, "demandes_info", did, {"statut": statut, "reponse": rep_, "repondu_par": utilisateur_courant()["nom"],
                                                                 "date_reponse": date.today() if rep_ else None}) or ["demandes_info"],
                         action=f"Demande d'information {did} : {statut}")
                flash("Demande mise à jour.")


def page_espace_client() -> None:
    data = charger()
    moi = utilisateur_courant()
    numero_wa = CABINET["whatsapp"] or CABINET["telephone"]
    tete, bouton = st.columns([3, 1.3], vertical_alignment="center")
    tete.markdown(f"## 👋 Espace client\n{html.escape(CABINET['nom'])}")
    lien = lien_whatsapp(numero_wa, message_wa_client(moi["nom"]))
    if lien:
        bouton.link_button("💬 Nous écrire sur WhatsApp", lien, **PLEINE_LARGEUR)
    if est_demo():
        st.info("Mode démonstration : aperçu de ce que voit un client. Rien n'est enregistré et aucun e-mail n'est envoyé.")
    st.session_state.pop("bienvenue_client", None)

    c = client_du_compte(data)
    if c is None:
        _espace_client_nouveau(data, moi)
    else:
        _espace_client_enregistre(data, moi, c, numero_wa)


def _espace_client_nouveau(data: dict, moi: dict) -> None:
    st.markdown("#### Faites-nous connaître votre projet")
    st.caption("Renseignez vos coordonnées : un membre de l'équipe vous recontactera.")
    onglet, = st.tabs(["➕ Nouveau client"])
    with onglet:
        with st.form(cle("form_client_en_ligne")):
            a, b = st.columns(2)
            nom = a.text_input("Nom complet *", moi["nom"] if moi["nom"] != "Utilisateur démo" else "", max_chars=80)
            type_ = b.selectbox("Vous êtes", TYPES_CLIENT)
            tel = a.text_input("Téléphone (WhatsApp de préférence) *", max_chars=20, placeholder="70 12 34 56 ou +226 70 12 34 56")
            mail = b.text_input("E-mail", moi["identifiant"] if "@" in moi["identifiant"] else "", max_chars=120, placeholder="nom@domaine.com")
            ville = a.text_input("Ville / quartier", max_chars=60)
            message = st.text_area("Votre besoin ou votre message", max_chars=1000, height=120,
                                   placeholder="Ex. : construction d'une villa R+1 à Ouaga 2000, étude de structure…")
            if st.form_submit_button("Envoyer mes coordonnées", type="primary"):
                propre, erreur = controler_client({"nom": nom, "type": type_, "telephone": tel, "email": mail, "ville": ville, "message": message}, data)
                if erreur:
                    st.error(erreur)
                    return
                nom = propre["nom"]
                nouveau = {**propre, "source": SOURCE_EN_LIGNE, "notes": "", "date_creation": f"{date.today():%Y-%m-%d}"}
                ref = {}

                def creer(d):
                    if not est_demo() and client_du_compte(d):  # une seule fiche par compte
                        return []
                    ref["id"] = ajouter(d, "clients", "CL", dict(nouveau))
                    if not est_demo():
                        u = d["utilisateurs"]
                        i = u.index[(u["identifiant"] == moi["identifiant"]) & (u["role"] == "Client")]
                        if len(i):
                            maj(d, "utilisateurs", u.loc[i[0], "id"], {"client_id": ref["id"]})
                        return ["clients", "utilisateurs"]
                    return ["clients"]
                modifier(creer, action=f"Nouveau client en ligne : {nom}", ignorer_droits=True, permission="portail.fiche_creer")
                if est_demo():
                    st.session_state["demo_client_id"] = ref["id"]
                    envoi = (False, "mode démonstration : aucun e-mail envoyé")
                else:
                    with st.spinner("Transmission de votre demande…"):
                        envoi = notifier_cabinet(f"Nouveau client en ligne : {nom}", "Un nouveau client vient de s'enregistrer", nouveau, ref["id"])
                    modifier(lambda d: ajouter(d, "journal", "JN", {"date_heure": f"{datetime.now():%Y-%m-%d %H:%M:%S}", "utilisateur": "système",
                                                                  "action": ("Notification e-mail envoyée : " if envoi[0] else "Notification e-mail non envoyée : ") + envoi[1]}) and ["journal"],
                             ignorer_droits=True, permission="portail.fiche_creer")
                flash("Merci ! Vos coordonnées ont bien été enregistrées.")


def _espace_client_enregistre(data: dict, moi: dict, c: dict, numero_wa: str) -> None:
    nom_aff = html.escape(c["nom"].split()[0] if c["nom"] else "")
    st.success(f"✅ Merci {nom_aff}, nous avons bien reçu votre message.")
    st.markdown(
        f"""<div style="border:1px solid rgba(80,160,255,.35);border-radius:14px;padding:20px 24px;background:rgba(40,100,200,.10);margin:8px 0 14px">
<h4 style="margin:0 0 8px">Merci pour votre intérêt et votre confiance 🙏</h4>
<p style="margin:0 0 8px">Votre demande (référence <b>{html.escape(c['id'])}</b>) est bien arrivée chez <b>{html.escape(CABINET['nom'])}</b>.
<b>Vous êtes notre priorité</b> : un membre de notre équipe vous recontactera dans les meilleurs délais
au <b>{html.escape(c['telephone'])}</b>.</p>
<p style="margin:0;opacity:.85">Vous préférez échanger tout de suite ? Écrivez-nous sur WhatsApp avec le bouton en haut de la page.</p></div>""",
        unsafe_allow_html=True)

    t_infos, t_modif, t_suppr = st.tabs(["Ma demande", "✏️ Mes coordonnées", "🗑️ Supprimer mon compte"])
    with t_infos:
        st.markdown(f"**Nom :** {html.escape(c['nom'])}  \n**Type :** {html.escape(c['type'])}  \n**Téléphone :** {html.escape(c['telephone'])}  \n"
                    f"**E-mail :** {html.escape(c['email'] or '—')}  \n**Ville :** {html.escape(c['ville'] or '—')}")
        if c.get("message"):
            st.markdown("**Votre message :**")
            st.text(c["message"])

    with t_modif:
        with st.form(cle("form_modif_client")):
            a, b = st.columns(2)
            nom = a.text_input("Nom complet *", c["nom"], max_chars=80)
            type_ = b.selectbox("Vous êtes", TYPES_CLIENT, TYPES_CLIENT.index(c["type"]) if c["type"] in TYPES_CLIENT else 0)
            tel = a.text_input("Téléphone *", c["telephone"], max_chars=20)
            mail = b.text_input("E-mail", c["email"], max_chars=120)
            ville = a.text_input("Ville / quartier", c["ville"], max_chars=60)
            message = st.text_area("Votre besoin ou votre message", c.get("message", ""), max_chars=1000, height=120)
            if st.form_submit_button("Enregistrer les modifications", type="primary"):
                valeurs, erreur = controler_client({"nom": nom, "type": type_, "telephone": tel, "email": mail, "ville": ville, "message": message},
                                                   data, ident_exclu=c["id"])
                if erreur:
                    st.error(erreur)
                else:
                    nom = valeurs["nom"]
                    modifier(lambda d: (maj(d, "clients", c["id"], valeurs) or ["clients"]) if proprietaire(d, c["id"]) else [],
                             action=f"Client en ligne : coordonnées modifiées ({c['id']})", ignorer_droits=True, permission="portail.fiche_modifier")
                    if not est_demo():
                        notifier_cabinet(f"Client en ligne mis à jour : {nom}", "Un client a modifié ses coordonnées",
                                         {**valeurs, "source": SOURCE_EN_LIGNE}, c["id"])
                    flash("Vos coordonnées ont été mises à jour.")

    with t_suppr:
        a_devis = not data["devis"][data["devis"]["client_id"] == c["id"]].empty
        if a_devis:
            st.warning("Votre dossier contient déjà des devis : il ne peut pas être supprimé en ligne. "
                       "Contactez-nous directement, nous vous répondrons rapidement.")
            lien = lien_whatsapp(numero_wa, message_wa_client(moi["nom"]) + " Je souhaite la suppression de mes données.")
            if lien:
                st.link_button("💬 Écrire sur WhatsApp", lien)
        else:
            st.write("Si vous ne souhaitez plus être contacté, vous pouvez supprimer votre fiche **et** votre compte. "
                     "Cette action est définitive.")
            sur = st.checkbox("Je confirme vouloir supprimer mes coordonnées et mon compte.", key=cle("conf_suppr_client"))
            if st.button("Supprimer définitivement", type="primary", disabled=not sur, key=cle("btn_suppr_client")):
                def effacer(d):
                    if not proprietaire(d, c["id"]):  # jamais le dossier d'un autre
                        return []
                    supprimer(d, "clients", c["id"])
                    d["interactions"] = d["interactions"][d["interactions"]["client_id"] != c["id"]].reset_index(drop=True)
                    d["demandes_info"] = d["demandes_info"][d["demandes_info"]["client_id"] != c["id"]].reset_index(drop=True)
                    d["decisions_devis"] = d["decisions_devis"][d["decisions_devis"]["client_id"] != c["id"]].reset_index(drop=True)
                    touche = ["clients", "interactions", "demandes_info", "decisions_devis"]
                    if not est_demo():
                        u = d["utilisateurs"]
                        # seulement SON propre compte, et seulement s'il est de rôle Client
                        d["utilisateurs"] = u[~((u["identifiant"] == moi["identifiant"]) & (u["role"] == "Client"))].reset_index(drop=True)
                        touche.append("utilisateurs")
                    return touche
                modifier(effacer, action=f"Client en ligne : fiche et compte supprimés ({c['id']})", ignorer_droits=True, permission="portail.fiche_supprimer")
                if not est_demo():
                    notifier_cabinet(f"Client en ligne supprimé : {c['nom']}", "Un client a supprimé sa fiche et son compte",
                                     {**c, "source": SOURCE_EN_LIGNE}, c["id"])
                    st.session_state.pop("user", None)
                    st.session_state["message_portail"] = "Votre fiche et votre compte ont bien été supprimés. Merci de votre visite."
                else:
                    st.session_state.pop("demo_client_id", None)
                flash("Votre fiche a été supprimée.")



def portail() -> None:
    """Mode réel : connexion obligatoire (mot de passe, e-mail vérifié, MFA). Premier lancement : création de l'administrateur."""
    if est_demo() or st.session_state.get("user"):
        return
    users = charger()["utilisateurs"]
    attente = st.session_state.get("auth_attente")
    if attente and time.time() - attente["debut"] > DELAI_ETAPE_S:
        st.session_state.pop("auth_attente", None)
        st.session_state["message_session"] = "L'étape de connexion a expiré. Recommencez."
        attente = None
    _, centre, _ = st.columns([1, 1.3, 1])
    with centre:
        st.markdown("## 🏗️ PILOT-CABINET")
        if users.empty:
            ecran_premier_admin()
        elif attente:
            {"verification": ecran_verification, "mfa_inscription": ecran_mfa_inscription,
             "mfa_verif": ecran_mfa_verification, "mfa_codes": ecran_mfa_codes}[attente["etape"]](users)
        else:
            if st.session_state.get("message_session"):
                st.info(st.session_state.pop("message_session"))
            if st.session_state.get("message_portail"):
                st.success(st.session_state.pop("message_portail"))
            t_conn, t_ins, t_oubli = st.tabs(["Connexion", "Créer un compte client", "Mot de passe oublié"])
            with t_ins:
                formulaire_inscription_client(users)
            with t_oubli:
                formulaire_oubli(users)
            with t_conn:
                with st.form("connexion"):
                    ident = st.text_input("Identifiant", max_chars=120)
                    mdp = st.text_input("Mot de passe", type="password", max_chars=100)
                    valide = st.form_submit_button("Se connecter", type="primary")
                if valide:
                    r = tenter_connexion(ident, mdp)
                    if r["etat"] == "verrou":
                        st.error(texte_attente(r["reste"]))
                    elif r["etat"] == "ok":
                        poursuivre_connexion(r["ligne"])
                    else:
                        st.error("Identifiant ou mot de passe incorrect.")
    st.stop()


# =============================================================================
# ACTIVATION (version installée) : code fourni par le cabinet, demandé une seule fois avant tout compte
# =============================================================================
ACTIVATION_ESSAIS_MAX = 5
ACTIVATION_BLOCAGE_MIN = 15


def licence_config() -> list[dict]:
    """Codes d'activation valides (empreintes PBKDF2 uniquement, jamais le code). Liste vide = pas d'activation exigée."""
    fichier = Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / "licence.json"
    try:
        donnees = json.loads(fichier.read_text(encoding="utf-8"))
        return [e for e in donnees.get("codes", []) if {"nom", "sel", "empreinte", "iterations"} <= set(e)]
    except (OSError, ValueError, AttributeError):
        return []


def empreinte_code(code: str, entree: dict) -> str:
    return hashlib.pbkdf2_hmac("sha256", code.encode("utf-8"), bytes.fromhex(entree["sel"]), int(entree["iterations"])).hex()


def jeton_activation(entree: dict) -> str:
    return hmac.new(bytes.fromhex(entree["empreinte"]), b"pilot-cabinet-activation:" + entree["nom"].encode("utf-8"), hashlib.sha256).hexdigest()


def activation_valide(codes: list[dict]) -> bool:
    try:
        jeton = json.loads((DOSSIER / "activation.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return False
    return any(hmac.compare_digest(str(jeton.get("jeton", "")), jeton_activation(e)) for e in codes)


def controle_activation() -> None:
    """Bloque tout (création de compte comprise) tant que le code d'activation du cabinet n'a pas été saisi sur cet ordinateur."""
    codes = licence_config()
    if not codes or activation_valide(codes):
        return
    fichier_essais = DOSSIER / "activation_essais.json"
    try:
        etat = json.loads(fichier_essais.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        etat = {"echecs": 0, "debloque": 0}
    maintenant = time.time()
    st.markdown("<div style='height:8vh'></div>", unsafe_allow_html=True)
    _, centre, _ = st.columns([1, 1.4, 1])
    with centre:
        st.markdown("## 🔐 Activation de PILOT-CABINET")
        st.caption("Cette application est réservée. Saisissez le code d'activation remis par le cabinet (demandé une seule fois sur cet ordinateur).")
        if etat.get("debloque", 0) > maintenant:
            st.error(f"Trop d'essais. Réessayez dans {int((etat['debloque'] - maintenant) // 60) + 1} minute(s).")
            st.stop()
        with st.form("form_activation"):
            code = st.text_input("Code d'activation", type="password", max_chars=128)
            valider = st.form_submit_button("Activer", type="primary", **PLEINE_LARGEUR)
        if valider:
            code = code.strip()
            trouve = next((e for e in codes if code and hmac.compare_digest(empreinte_code(code, e), e["empreinte"])), None)
            if trouve:
                (DOSSIER / "activation.json").write_text(json.dumps({"code": trouve["nom"], "jeton": jeton_activation(trouve),
                                                                   "date": datetime.now().isoformat(timespec="seconds")}), encoding="utf-8")
                with contextlib.suppress(OSError):
                    fichier_essais.unlink()
                st.rerun()
            etat["echecs"] = int(etat.get("echecs", 0)) + 1
            if etat["echecs"] >= ACTIVATION_ESSAIS_MAX:
                etat = {"echecs": 0, "debloque": maintenant + ACTIVATION_BLOCAGE_MIN * 60}
                st.error(f"Trop d'essais : accès bloqué {ACTIVATION_BLOCAGE_MIN} minutes.")
            else:
                st.error("Code d'activation incorrect.")
            with contextlib.suppress(OSError):
                fichier_essais.write_text(json.dumps(etat), encoding="utf-8")
    st.stop()


def main() -> None:
    st.set_page_config(page_title="PILOT-CABINET", page_icon="🏗️", layout="wide")
    appliquer_theme_sombre()
    design_et_bandeau()
    controle_activation()
    controle_acces()
    bloc_identite_sidebar()

    if lire_secret("demo_autorise") is False:  # lien public réservé aux vraies données
        st.session_state["demo"] = False
    else:
        with st.sidebar:
            st.toggle("Mode démonstration", value=True, key="demo",
                      help="Données fictives pour découvrir l'outil. Désactivez pour travailler sur vos vraies données.")
    portail()

    donnees_courantes = charger()
    valider_session(donnees_courantes)  # expiration, compte actif, rôle à jour : contrôlé à CHAQUE exécution
    memoriser_vue(donnees_courantes)    # base de la détection des modifications concurrentes
    appliquer_parametres(donnees_courantes)
    sections = {
        "Pilotage": [(page_tableau_de_bord, "Dashboard", ":material/dashboard:", "accueil"),
                     (page_calendrier, "Calendrier", ":material/calendar_month:", "calendrier")],
        "Commercial": [(page_clients, "Clients (CRM)", ":material/groups:", "clients"),
                       (page_devis, "Devis et contrats", ":material/description:", "devis"),
                       (page_marketing, "Marketing", ":material/campaign:", "marketing")],
        "Production": [(page_chantiers, "Projets", ":material/construction:", "chantiers"),
                       (page_fiche_chantier, "Fiche projet", ":material/assignment:", "fiche_chantier"),
                       (page_taches, "Tâches", ":material/checklist:", "taches"),
                       (page_documents, "Documents", ":material/folder:", "documents"),
                       (page_equipe, "Équipe", ":material/group:", "equipe")],
        "Achats": [(page_achats, "Achats", ":material/shopping_cart:", "achats"),
                   (page_fournisseurs, "Fournisseurs", ":material/local_shipping:", "fournisseurs")],
        "États financiers": [(page_factures, "Facturation", ":material/receipt_long:", "factures"),
                    (page_paiements, "Paiements", ":material/payments:", "paiements"),
                    (page_finance, "États financiers", ":material/account_balance:", "finance"),
                    (page_budget, "Budget", ":material/paid:", "budget")],
        "Analyse": [(page_prevision, "Prévisions", ":material/insights:", "prevision"),
                    (page_reporting, "Rapports", ":material/summarize:", "reporting")],
        "Espace client": [(page_espace_client, "Espace client", ":material/person_add:", "espace_client"),
                          (page_portail, "Mon portail", ":material/folder_shared:", "portail")],
        "Système": [(page_parametres, "Paramètres", ":material/settings:", "parametres"),
                    (page_administration, "Administration", ":material/admin_panel_settings:", "admin")],
    }
    role = utilisateur_courant()["role"]
    autorisees = ROLES[role]["pages"]
    groupes = {nom: [st.Page(garder_page(fn, url), title=titre, icon=icone, url_path=url, default=(url in ("accueil", "espace_client")))
                     for fn, titre, icone, url in lignes if url in autorisees] for nom, lignes in sections.items()}
    groupes = {n: p for n, p in groupes.items() if p}
    PAGES.update({p.url_path: p for lst in groupes.values() for p in lst})
    navigation = st.navigation(groupes)

    with st.sidebar:
        if est_demo():
            st.selectbox("Simuler un rôle", list(ROLES), key="role_demo", help="Voir l'outil comme le verrait chaque type d'utilisateur.")
            st.warning("Données FICTIVES. Rien n'est enregistré.")
        else:
            if role != "Client":
                st.success("Base : " + ("Google Sheets" if mode_sheets() else FICHIER_DONNEES.name))
            if mode_sheets() and role != "Client" and st.button("Actualiser"):
                lire_sheets.clear()
                st.rerun()
            if st.button("Se déconnecter", **PLEINE_LARGEUR):
                fermer_session("Vous êtes déconnecté.")
        if "reporting" in autorisees:
            st.download_button("Exporter toutes les données (Excel)", export_excel(charger()),
                               f"pilot_cabinet_{date.today():%Y%m%d}.xlsx", **PLEINE_LARGEUR)
        sauvegardes = lister_sauvegardes()
        if not est_demo() and role != "Client":
            dernier = f"{datetime.fromtimestamp(sauvegardes[0].stat().st_mtime):%d/%m/%Y %H:%M}" if sauvegardes else "aucune"
            st.markdown(f'<div class="puce" style="width:100%;flex-direction:column;align-items:flex-start;gap:2px">'
                        f'<span class="kpi-sous" style="font-size:.7rem">DERNIÈRE SAUVEGARDE</span><b>{dernier}</b></div>', unsafe_allow_html=True)

    if "flash" in st.session_state:
        st.toast(st.session_state.pop("flash"), icon="✅")
    if st.session_state.get("_alerte"):
        st.warning(st.session_state.pop("_alerte"), icon="⚠️")
    navigation.run()


if __name__ == "__main__":
    main()