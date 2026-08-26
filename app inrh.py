"""
App Python (pandas + SQLite) pour :
  1. Importer des fichiers CSV / Excel dans une base de données SQLite
  2. Poser des questions (requêtes SQL) sur ces données depuis le terminal

Utilisation :
    python app.py

Base de données créée automatiquement : ma_base.db
"""

import os
import re
import sqlite3
import unicodedata
import pandas as pd

DB_PATH = "ma_base.db"


# ----------------------------------------------------------------------
# 1) OUTILS
# ----------------------------------------------------------------------

def nettoyer_nom(nom: str) -> str:
    """Transforme un nom de fichier/feuille en nom de table SQL valide."""
    nom = os.path.splitext(nom)[0]
    nom = re.sub(r"[^a-zA-Z0-9_]", "_", nom)
    nom = nom.strip("_").lower()
    if not nom:
        nom = "table_sans_nom"
    if nom[0].isdigit():
        nom = "t_" + nom
    return nom


def connexion():
    return sqlite3.connect(DB_PATH)


def sans_accent(texte: str) -> str:
    """Retire les accents d'un texte (Laâyoune -> Laayoune) pour comparaison."""
    if not isinstance(texte, str):
        return texte
    return "".join(
        c for c in unicodedata.normalize("NFD", texte)
        if unicodedata.category(c) != "Mn"
    ).lower()


# ----------------------------------------------------------------------
# 2) IMPORTER DES FICHIERS (CSV / EXCEL) DANS LA BASE
# ----------------------------------------------------------------------

def importer_fichier(chemin: str, conn):
    """Lit un fichier CSV ou Excel et le sauvegarde dans la base SQLite.
    Pour Excel, chaque feuille devient une table à part."""

    extension = os.path.splitext(chemin)[1].lower()
    nom_fichier = os.path.basename(chemin)

    try:
        if extension == ".csv":
            df = pd.read_csv(chemin)
            table = nettoyer_nom(nom_fichier)
            df.to_sql(table, conn, if_exists="replace", index=False)
            print(f"  ✅ {nom_fichier} -> table '{table}' ({len(df)} lignes)")

        elif extension in (".xlsx", ".xls") and _est_fichier_peche(chemin):
            importer_fichier_peche(chemin, conn)

        elif extension in (".xlsx", ".xls"):
            feuilles = pd.read_excel(chemin, sheet_name=None)  # dict {feuille: df}
            base = nettoyer_nom(nom_fichier)
            for nom_feuille, df in feuilles.items():
                table = nettoyer_nom(f"{base}_{nom_feuille}")
                df.to_sql(table, conn, if_exists="replace", index=False)
                print(f"  ✅ {nom_fichier} [{nom_feuille}] -> table '{table}' ({len(df)} lignes)")

        else:
            print(f"  ⚠️  Fichier ignoré (extension non supportée) : {nom_fichier}")

    except Exception as e:
        print(f"  ❌ Erreur avec {nom_fichier} : {e}")


JOURS_FR = {
    0: "lundi", 1: "mardi", 2: "mercredi", 3: "jeudi",
    4: "vendredi", 5: "samedi", 6: "dimanche",
}

TABLE_PECHE = "activite_peche"


def _est_fichier_peche(chemin: str) -> bool:
    """Détecte si le fichier Excel est un 'Suivi d'activité CAPI' (pêche)."""
    try:
        brut = pd.read_excel(chemin, header=None, nrows=25)
        return brut.astype(str).apply(
            lambda col: col.str.contains("DATE_EXPLOITATION", na=False)
        ).any().any()
    except Exception:
        return False


def importer_fichier_peche(chemin: str, conn):
    """Importe un fichier 'Suivi d'activité CAPI' (poisson) dans la table
    unique 'activite_peche', en extrayant automatiquement la ville depuis
    le titre du fichier (ex: 'CAPI Boujdour' -> 'Boujdour')."""

    nom_fichier = os.path.basename(chemin)
    brut = pd.read_excel(chemin, header=None)

    # 1) Trouver la ligne d'en-tête (celle qui contient DATE_EXPLOITATION)
    ligne_entete = None
    for i, ligne in brut.iterrows():
        if ligne.astype(str).str.contains("DATE_EXPLOITATION", na=False).any():
            ligne_entete = i
            break
    if ligne_entete is None:
        print(f"  ❌ Format non reconnu dans {nom_fichier}")
        return

    # 2) Trouver la ville (cellule contenant 'CAPI ...')
    ville = "Inconnue"
    for i, ligne in brut.iterrows():
        for val in ligne:
            if isinstance(val, str) and "CAPI" in val.upper():
                ville = val.upper().replace("CAPI", "").strip().title()
                break
        if ville != "Inconnue":
            break

    # 3) Reconstruire le tableau avec les vrais en-têtes
    df = pd.read_excel(chemin, header=ligne_entete)
    df = df.dropna(how="all")
    df = df.loc[:, ~df.columns.astype(str).str.contains("^Unnamed")]
    df.columns = [str(c).strip() for c in df.columns]

    if "DATE_EXPLOITATION" not in df.columns:
        print(f"  ❌ Colonne DATE_EXPLOITATION introuvable dans {nom_fichier}")
        return

    df = df.rename(columns={"DATE_EXPLOITATION": "date"})
    df["date"] = pd.to_datetime(df["date"], dayfirst=True, errors="coerce")
    df["ville"] = ville
    df["jour_semaine"] = df["date"].dt.weekday.map(JOURS_FR)

    # 4) Fusionner avec les données déjà en base (pour éviter les doublons)
    try:
        existant = pd.read_sql_query(f"SELECT * FROM {TABLE_PECHE}", conn)
        existant["date"] = pd.to_datetime(existant["date"], errors="coerce")
        df = pd.concat([existant, df], ignore_index=True)
    except Exception:
        pass  # la table n'existe pas encore, pas grave

    df = df.drop_duplicates()
    df.to_sql(TABLE_PECHE, conn, if_exists="replace", index=False)
    print(f"  ✅ {nom_fichier} -> table '{TABLE_PECHE}' (ville: {ville}, {len(df)} lignes au total)")


MOTS_COLONNES = {
    "poids": "Poids_total", "kilo": "Poids_total", "kg": "Poids_total",
    "quantite": "Poids_total", "quantité": "Poids_total",
    "bateau": "NOM_BATEAU", "navire": "NOM_BATEAU",
    "code": "CODE_BATEAU",
    "espece": "CAT_ESPECE", "espèce": "CAT_ESPECE", "categorie": "CAT_ESPECE",
    "destination": "DESIG_DESTINATION",
}

JOURS_LISTE = ["lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi", "dimanche"]


def poser_question_intelligente(texte: str):
    """Comprend une question en langage libre (jour, ville, colonnes demandées)
    et renvoie exactement les lignes et colonnes concernées.
    Exemples : 'poids et bateau du lundi à Boujdour'
               'destination du jeudi toutes les villes'
    """
    texte_norm = sans_accent(texte)

    conn = connexion()
    try:
        df = pd.read_sql_query(f"SELECT * FROM {TABLE_PECHE}", conn)
    except Exception:
        print("⚠️  Aucune donnée de pêche importée pour l'instant.")
        conn.close()
        return
    conn.close()

    # 1) Détecter le jour demandé
    jour_trouve = next((j for j in JOURS_LISTE if j in texte_norm), None)

    # 2) Détecter la ville demandée (parmi celles présentes dans la base)
    villes_dispo = df["ville"].dropna().unique()
    ville_trouvee = next(
        (v for v in villes_dispo if sans_accent(v) in texte_norm), None
    )

    # 3) Détecter les colonnes demandées
    colonnes_demandees = [
        col for mot, col in MOTS_COLONNES.items() if mot in texte_norm
    ]
    colonnes_demandees = list(dict.fromkeys(colonnes_demandees))  # sans doublons

    # 4) Filtrer les lignes
    resultat = df.copy()
    if jour_trouve:
        resultat = resultat[resultat["jour_semaine"] == jour_trouve]
    if ville_trouvee:
        resultat = resultat[resultat["ville"] == ville_trouvee]

    if resultat.empty:
        print("⚠️  Aucune donnée ne correspond à ta question.")
        return

    # 5) Construire les colonnes finales : date + ville toujours présentes,
    #    puis les colonnes demandées, sinon toutes les colonnes par défaut
    if colonnes_demandees:
        colonnes_finales = ["date", "ville"] + [
            c for c in colonnes_demandees if c not in ("date", "ville")
        ]
    else:
        colonnes_finales = [
            "date", "ville", "NOM_BATEAU", "CODE_BATEAU",
            "CAT_ESPECE", "Poids_total", "DESIG_DESTINATION",
        ]
    colonnes_finales = [c for c in colonnes_finales if c in resultat.columns]

    resultat["date"] = pd.to_datetime(resultat["date"], errors="coerce").dt.strftime("%d-%m-%Y")
    resultat = resultat[colonnes_finales].sort_values(["ville"] + (["NOM_BATEAU"] if "NOM_BATEAU" in colonnes_finales else []))

    print(f"\n🧠 Compris : jour = {jour_trouve or 'tous'}, ville = {ville_trouvee or 'toutes'}, colonnes = {colonnes_demandees or 'toutes'}")
    print(f"({len(resultat)} lignes)\n")
    print(resultat.to_string(index=False))
    print()


def chercher_par_jour_toutes_villes(jour_demande: str):
    """Renvoie, pour un jour de la semaine donné, la liste complète des
    lignes (bateau par bateau) pour TOUTES les villes présentes dans la base,
    avec une colonne 'ville' pour les distinguer."""

    jour_demande = jour_demande.strip().lower()
    conn = connexion()
    try:
        df = pd.read_sql_query(f"SELECT * FROM {TABLE_PECHE}", conn)
    except Exception:
        print("⚠️  Aucune donnée de pêche importée pour l'instant.")
        conn.close()
        return
    conn.close()

    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    resultat = df[df["jour_semaine"] == jour_demande].copy()

    if resultat.empty:
        print(f"⚠️  Aucune donnée trouvée pour '{jour_demande}'.")
        return

    resultat["date"] = resultat["date"].dt.strftime("%d-%m-%Y")

    colonnes = [
        "date", "ville", "NOM_BATEAU", "CODE_BATEAU",
        "CAT_ESPECE", "Poids_total", "DESIG_DESTINATION",
    ]
    colonnes = [c for c in colonnes if c in resultat.columns]
    resultat = resultat[colonnes].sort_values(["ville", "NOM_BATEAU"])

    print(f"\n📅 Détail pour '{jour_demande}' — toutes les villes ({len(resultat)} lignes) :\n")
    print(resultat.to_string(index=False))
    print()


def chercher_par_jour_ville(jour_demande: str, ville_demande: str):
    """Renvoie, pour un jour de la semaine (ex: 'lundi') et une ville,
    la quantité totale de poisson (kg) par date."""

    jour_demande = jour_demande.strip().lower()
    conn = connexion()
    try:
        df = pd.read_sql_query(f"SELECT * FROM {TABLE_PECHE}", conn)
    except Exception:
        print("⚠️  Aucune donnée de pêche importée pour l'instant.")
        conn.close()
        return
    conn.close()

    df["date"] = pd.to_datetime(df["date"], errors="coerce")

    ville_normalisee = sans_accent(ville_demande.strip())
    resultat = df[
        (df["jour_semaine"] == jour_demande)
        & (df["ville"].apply(sans_accent).str.contains(ville_normalisee))
    ].copy()

    if resultat.empty:
        print(f"⚠️  Aucune donnée trouvée pour '{jour_demande}' à '{ville_demande}'.")
        return

    resultat["date"] = resultat["date"].dt.strftime("%d-%m-%Y")
    colonnes = [
        "date", "ville", "NOM_BATEAU", "CODE_BATEAU",
        "CAT_ESPECE", "Poids_total", "DESIG_DESTINATION",
    ]
    colonnes = [c for c in colonnes if c in resultat.columns]
    resultat = resultat[colonnes].sort_values("NOM_BATEAU")

    print(f"\n📅 Détail pour '{jour_demande}' à '{ville_demande}' ({len(resultat)} lignes) :\n")
    print(resultat.to_string(index=False))
    print()


def importer_dossier(dossier: str):
    """Parcourt un dossier et importe tous les CSV/Excel trouvés."""
    if not os.path.isdir(dossier):
        print("❌ Ce dossier n'existe pas.")
        return

    fichiers = [
        f for f in os.listdir(dossier)
        if f.lower().endswith((".csv", ".xlsx", ".xls"))
    ]

    if not fichiers:
        print("⚠️  Aucun fichier CSV/Excel trouvé dans ce dossier.")
        return

    conn = connexion()
    print(f"\n📥 Import de {len(fichiers)} fichier(s)...\n")
    for f in fichiers:
        importer_fichier(os.path.join(dossier, f), conn)
    conn.commit()
    conn.close()
    print("\n✅ Import terminé.\n")


# ----------------------------------------------------------------------
# 3) VOIR LES TABLES DISPONIBLES
# ----------------------------------------------------------------------

def lister_tables():
    conn = connexion()
    df = pd.read_sql_query(
        "SELECT name FROM sqlite_master WHERE type='table';", conn
    )
    conn.close()

    if df.empty:
        print("⚠️  Aucune table pour l'instant. Importe d'abord des fichiers.")
        return

    print("\n📋 Tables disponibles :")
    for nom in df["name"]:
        print(f"  - {nom}")
    print()


def apercu_table(nom_table: str):
    conn = connexion()
    try:
        df = pd.read_sql_query(f"SELECT * FROM {nom_table} LIMIT 5;", conn)
        print(f"\n🔎 Aperçu de '{nom_table}' (5 premières lignes) :")
        print(df.to_string(index=False))
        print(f"\nColonnes : {list(df.columns)}\n")
    except Exception as e:
        print(f"❌ Erreur : {e}")
    finally:
        conn.close()


# ----------------------------------------------------------------------
# 4) POSER DES QUESTIONS (REQUÊTES SQL)
# ----------------------------------------------------------------------

def poser_question(requete_sql: str):
    conn = connexion()
    try:
        df = pd.read_sql_query(requete_sql, conn)
        if df.empty:
            print("⚠️  Aucun résultat.")
        else:
            print(df.to_string(index=False))
    except Exception as e:
        print(f"❌ Erreur SQL : {e}")
    finally:
        conn.close()


# ----------------------------------------------------------------------
# 5) MENU PRINCIPAL (TERMINAL)
# ----------------------------------------------------------------------

def menu():
    print("=" * 55)
    print(" APP DE GESTION DE FICHIERS -> BASE DE DONNÉES (SQLite)")
    print("=" * 55)

    while True:
        print("\nQue veux-tu faire ?")
        print("  1. Importer des fichiers (CSV/Excel) depuis un dossier")
        print("  2. Voir les tables disponibles")
        print("  3. Voir un aperçu d'une table")
        print("  4. Poser une question (requête SQL)")
        print("  5. Question intelligente (langage libre : jour, ville, colonnes)")
        print("  6. Liste complète d'un jour pour TOUTES les villes")
        print("  7. Quitter")

        choix = input("\n> Ton choix (1-7) : ").strip()

        if choix == "1":
            dossier = input("📁 Chemin du dossier contenant les fichiers : ").strip()
            importer_dossier(dossier)

        elif choix == "2":
            lister_tables()

        elif choix == "3":
            table = input("Nom de la table : ").strip()
            apercu_table(table)

        elif choix == "4":
            print("Exemple : SELECT * FROM ma_table WHERE age > 25;")
            requete = input("💬 Ta requête SQL : ").strip()
            poser_question(requete)

        elif choix == "5":
            print("Exemples : 'poids et bateau du lundi à Boujdour' | 'destination du jeudi toutes les villes'")
            question = input("💬 Ta question : ").strip()
            poser_question_intelligente(question)

        elif choix == "6":
            jour = input("📆 Quel jour (lundi, mardi, ...) : ").strip()
            chercher_par_jour_toutes_villes(jour)

        elif choix == "7":
            print("👋 À bientôt !")
            break

        else:
            print("⚠️  Choix invalide, réessaie.")


if __name__ == "__main__":
    menu()
