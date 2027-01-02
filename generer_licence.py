"""Genere licence.json : les empreintes (jamais les codes en clair) des codes d'activation autorises.

Usage :  python generer_licence.py
- Donnez un nom a chaque code (ex. "Cabinet Keita") : un code par cabinet, pour pouvoir en retirer un seul plus tard.
- Le code doit avoir 12 caracteres minimum.
- Le fichier licence.json est ajoute au programme a la construction. NE LE METTEZ PAS sur GitHub public :
  copiez son contenu dans le secret GitHub LICENCE_JSON (voir LISEZ-MOI).
"""
import getpass
import json
import os
import secrets
import hashlib

FICHIER = "licence.json"
ITERATIONS = 600_000


def main() -> None:
    donnees = {"codes": []}
    if os.path.exists(FICHIER):
        donnees = json.load(open(FICHIER, encoding="utf-8"))
    while True:
        nom = input("Nom du titulaire de ce code (vide pour terminer) : ").strip()
        if not nom:
            break
        code = getpass.getpass("Code d'activation (12 caracteres minimum) : ")
        if len(code) < 12 or code != getpass.getpass("Confirmez le code : "):
            print("Code trop court ou different : recommencez.")
            continue
        sel = secrets.token_bytes(16)
        empreinte = hashlib.pbkdf2_hmac("sha256", code.encode("utf-8"), sel, ITERATIONS).hex()
        donnees["codes"] = [c for c in donnees["codes"] if c["nom"] != nom] + [
            {"nom": nom, "sel": sel.hex(), "empreinte": empreinte, "iterations": ITERATIONS}]
        print(f"Code enregistre pour « {nom} ».")
    json.dump(donnees, open(FICHIER, "w", encoding="utf-8"), indent=1)
    print(f"\n{FICHIER} ecrit ({len(donnees['codes'])} code(s)). Contenu a copier dans le secret GitHub LICENCE_JSON :\n")
    print(json.dumps(donnees))


if __name__ == "__main__":
    main()
