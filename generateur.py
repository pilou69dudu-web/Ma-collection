import pandas as pd
import json
import os
import re
import requests
import time
import math
import hashlib

# =====================================================================
# CONFIGURATION AUTOMATIQUE
# =====================================================================
nom_fichier_excel = "00_Mes vinyles.xlsm" if os.path.exists("00_Mes vinyles.xlsm") else "00_Mes vinyles.xlsx"
nom_fichier_wanted = "01_Liste achat.xlsx"
fichier_cache = "vinyles_cache.json"

CONSUMER_KEY = "pTrgAPVrGOUYZbQrFbbh"
CONSUMER_SECRET = "XnsdSqnEoZQHJLjtEhVwffLFSYNJTYmV"
# =====================================================================

if not os.path.exists("pochettes"):
    os.makedirs("pochettes")

cache_donnees = {}
cache_existe = os.path.exists(fichier_cache)

if cache_existe:
    try:
        with open(fichier_cache, 'r', encoding='utf-8') as f:
            cache_donnees = json.load(f)
        print(f"💾 Cache historique chargé : {len(cache_donnees)} vinyles en mémoire.")
    except Exception as e:
        print(f"⚠️ Impossible de lire le cache, il sera réinitialisé : {e}")
        cache_existe = False

def extraire_id_discogs(url):
    if pd.isna(url):
        return None
    match = re.search(r"(?:release|master)/(\d+)", str(url))
    return match.group(1) if match else None

def telecharger_pochette(release_id, artiste, titre):
    # 1. On vérifie d'abord si une pochette personnalisée existe déjà dans le dossier pour cet ID
    if release_id:
        chemin_image = f"pochettes/{release_id}.jpg"
        if os.path.exists(chemin_image) and os.path.getsize(chemin_image) > 0:
            return chemin_image

    if not release_id:
        return "pochettes/placeholder.png"
    
    # 2. Sinon, on essaie de la récupérer via l'API Discogs
    try:
        url_api = f"https://api.discogs.com/releases/{release_id}"
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
            "Authorization": f"Discogs key={CONSUMER_KEY}, secret={CONSUMER_SECRET}"
        }
        reponse = requests.get(url_api, headers=headers)
        
        if reponse.status_code == 200:
            images = reponse.json().get('images', [])
            if images:
                url_image = images[0].get('uri') or images[0].get('resource_url')
                if url_image:
                    img_req = requests.get(url_image, headers=headers)
                    if img_req.status_code == 200:
                        with open(chemin_image, 'wb') as handler:
                            handler.write(img_req.content)
                        print(f"📸 Image récupérée : {artiste} - {titre}")
                        time.sleep(1.5)
                        return chemin_image
            
            print(f"⚠️ Pas d'image trouvée sur Discogs pour l'ID {release_id} ({artiste} - {titre})")
            
        elif reponse.status_code == 429:
            print("🛑 Discogs bloque temporairement (trop de requêtes). Pause de 10 secondes...")
            time.sleep(10)
        else:
            print(f"❌ Erreur API Discogs (Code {reponse.status_code}) pour l'ID {release_id} ({artiste} - {titre})")
            
    except Exception as e:
        print(f"⚠️ Impossible de vérifier l'ID {release_id} ({artiste}) : {e}")
        
    return "pochettes/placeholder.png"

def recuperer_prix_haut(release_id):
    if not release_id:
        return None
    try:
        url_api = f"https://api.discogs.com/marketplace/price_suggestions/{release_id}"
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
            "Authorization": f"Discogs key={CONSUMER_KEY}, secret={CONSUMER_SECRET}"
        }
        reponse = requests.get(url_api, headers=headers)
        
        if reponse.status_code == 200:
            data = reponse.json()
            prix_brut = None
            if "Mint (M)" in data:
                prix_brut = data["Mint (M)"]["value"]
            elif "Near Mint (NM or M-)" in data:
                prix_brut = data["Near Mint (NM or M-)"]["value"]
            elif data.values():
                prix_brut = max(item["value"] for item in data.values() if isinstance(item, dict) and "value" in item)
            
            if prix_brut:
                return f"{math.ceil(prix_brut)}€"
        elif reponse.status_code == 429:
            time.sleep(3)
    except:
        pass
    return None

def formater_duree(val):
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    if not s or s.lower() == "nan":
        return ""
    if hasattr(val, "hour") and hasattr(val, "minute") and hasattr(val, "second"):
        if val.hour == 0:
            return f"{val.minute}:{val.second:02d}"
        return f"{val.hour}:{val.minute:02d}"
    m = re.fullmatch(r"0?(\d+):(\d{2}):00", s)
    if m:
        return f"{int(m.group(1))}:{m.group(2)}"
    if "/" not in s:
        m2 = re.fullmatch(r"0?(\d+):(\d{2})", s)
        if m2:
            return f"{int(m2.group(1))}:{m2.group(2)}"
    return s

# =====================================================================
# TRAITEMENT DU FICHIER PRINCIPAL (MES VINYLES)
# =====================================================================
try:
    print(f"📖 Lecture du fichier : {nom_fichier_excel}")
    df_brut = pd.read_excel(nom_fichier_excel, header=None)
    valeur_a1 = df_brut.iloc[0, 0]
    total_vinyles = str(int(float(valeur_a1))) if not pd.isna(valeur_a1) else "Non spécifié"
    df = pd.read_excel(nom_fichier_excel)
except Exception as e:
    print(f"Impossible de lire le fichier principal Excel : {e}")
    exit()

colonne_type = next((c for c in df.columns if any(k in str(c).lower() for k in ['album', 'compil', 'sing'])), df.columns[2])

# Identification des colonnes J (Titre A), L (BPM A), M (Titre B), O (BPM B)
colonne_titre_a = df.columns[9] if len(df.columns) > 9 else next((c for c in df.columns if 'titre' in str(c).lower()), df.columns[1])
colonne_bpm_a   = df.columns[11] if len(df.columns) > 11 else next((c for c in df.columns if 'bpm a' in str(c).lower()), 'Bpm A')
colonne_titre_b = df.columns[12] if len(df.columns) > 12 else next((c for c in df.columns if 'titre' in str(c).lower() and 'b' in str(c).lower()), 'Titre Face B')
colonne_bpm_b   = df.columns[14] if len(df.columns) > 14 else next((c for c in df.columns if 'bpm b' in str(c).lower()), 'Bpm B')

colonne_duree_a = next((c for c in df.columns if 'durée a' in str(c).lower() or 'duree a' in str(c).lower()), None)
colonne_duree_b = next((c for c in df.columns if 'durée b' in str(c).lower() or 'duree b' in str(c).lower()), None)

colonne_lien = next((c for c in df.columns if 'lien' in str(c).lower()), 'Lien')

colonne_genre = next((c for c in df.columns if 'genre' in str(c).lower()), None)
if not colonne_genre and len(df.columns) > 6:
    colonne_genre = df.columns[6]

colonne_a_vendre = next((c for c in df.columns if 'vendre' in str(c).lower() and 'qt' not in str(c).lower()), None)
colonne_qte_vente = next((c for c in df.columns if 'qt' in str(c).lower() and 'vendre' in str(c).lower()), 'Qté à vendre')

def generer_hash_ligne(row):
    artiste = str(row.get('ARTISTE', '')).strip().lower()
    titre = str(row.get(colonne_titre_a, '')).strip().lower() if colonne_titre_a else ""
    lien = str(row.get(colonne_lien, '')).strip().lower() if colonne_lien else ""
    chaine_identifiante = f"{artiste}|{titre}|{lien}"
    return hashlib.md5(chaine_identifiante.encode('utf-8')).hexdigest()

collection = []
nouveau_cache = {}
liste_genres_uniques = set()
liste_types_uniques = set() 

print(f"\nAnalyse de la collection en cours... (Total global : {total_vinyles})")

compteur_api = 0

for index, row in df.iterrows():
    artiste = str(row.get('ARTISTE', '')).strip()
    if not artiste or artiste == 'nan':
        continue
        
    hash_ligne = generer_hash_ligne(row)
    
    val_a_vendre = str(row.get(colonne_a_vendre, '')).strip().lower() if colonne_a_vendre else str(row.get('À vendre', '')).strip().lower()
    est_a_vendre = (val_a_vendre == 'oui')

    quantite = row.get('Qté', 1)
    try: quantite = int(quantite) if not pd.isna(quantite) else 1
    except: quantite = 1
    
    qte_a_vendre_val = row.get(colonne_qte_vente, 0)
    try: qte_vente = int(qte_a_vendre_val) if not pd.isna(qte_a_vendre_val) else 0
    except: qte_vente = 0

    titre_a = str(row.get(colonne_titre_a, '')).strip() if colonne_titre_a in row else ""
    if titre_a == 'nan': titre_a = ""
    
    titre_b = str(row.get(colonne_titre_b, '')).strip() if colonne_titre_b in row else ""
    if titre_b == 'nan': titre_b = ""

    bpm_a = str(row.get(colonne_bpm_a, '')).strip() if colonne_bpm_a in row else ""
    if bpm_a == 'nan': bpm_a = ""

    bpm_b = str(row.get(colonne_bpm_b, '')).strip() if colonne_bpm_b in row else ""
    if bpm_b == 'nan': bpm_b = ""

    duree_a = formater_duree(row.get(colonne_duree_a)) if colonne_duree_a and colonne_duree_a in row else ""
    duree_b = formater_duree(row.get(colonne_duree_b)) if colonne_duree_b and colonne_duree_b in row else ""

    if not cache_existe:
        est_nouveaute = False
    else:
        est_nouveaute = (hash_ligne not in cache_donnees)
    
    if hash_ligne in cache_donnees:
        viny_data = cache_donnees[hash_ligne]
        viny_data["isNew"] = est_nouveaute
        viny_data["a_vendre"] = est_a_vendre
        viny_data["qte_vente"] = qte_vente
        viny_data["qte"] = quantite
        viny_data["titleA"] = titre_a or viny_data.get("titleA", "")
        viny_data["titleB"] = titre_b or viny_data.get("titleB", "")
        viny_data["bpmA"] = bpm_a or viny_data.get("bpmA", "")
        viny_data["bpmB"] = bpm_b or viny_data.get("bpmB", "")
        if duree_a:
            viny_data["durationA"] = duree_a
        elif viny_data.get("durationA"):
            viny_data["durationA"] = formater_duree(viny_data["durationA"])
        if duree_b:
            viny_data["durationB"] = duree_b
        elif viny_data.get("durationB"):
            viny_data["durationB"] = formater_duree(viny_data["durationB"])
        
        genre_vinyl = str(row.get(colonne_genre, '')).strip()
        if genre_vinyl in ['nan', '']: 
            genre_vinyl = "N/C"
        viny_data["genre"] = genre_vinyl
        
        valeur_type = str(row.get(colonne_type, 'SINGLE')).strip().upper()
        if 'MEDLEY' in valeur_type: valeur_type = 'MEDLEY'
        elif 'JINGLE' in valeur_type: valeur_type = 'JINGLE'
        elif 'COMPIL' in valeur_type: valeur_type = 'COMPILS'
        elif valeur_type in ['NAN', '']: valeur_type = 'SINGLE'
        viny_data["type"] = valeur_type

        nouveau_cache[hash_ligne] = viny_data
        collection.append(viny_data)
        
        if viny_data.get("type"): liste_types_uniques.add(viny_data["type"])
        if viny_data.get("genre") and viny_data["genre"] != "N/C": liste_genres_uniques.add(viny_data["genre"].upper())
        continue

    compteur_api += 1
    lien_discogs = row.get(colonne_lien, '#')
    id_discogs = extraire_id_discogs(lien_discogs)
    
    chemin_pochette = telecharger_pochette(id_discogs, artiste, titre_a)
    prix_affiche = recuperer_prix_haut(id_discogs)
    
    if not prix_affiche or prix_affiche == "":
        valeur_prix_excel = str(row.get('Prix Haut', '')).strip()
        chiffres = re.findall(r"\d+", valeur_prix_excel)
        prix_affiche = f"{chiffres[0]}€" if chiffres else ""

    valeur_type = str(row.get(colonne_type, 'SINGLE')).strip().upper()
    if 'MEDLEY' in valeur_type: valeur_type = 'MEDLEY'
    elif 'JINGLE' in valeur_type: valeur_type = 'JINGLE'
    elif 'COMPIL' in valeur_type: valeur_type = 'COMPILS'
    elif valeur_type in ['NAN', '']: valeur_type = 'SINGLE'
    
    if valeur_type: liste_types_uniques.add(valeur_type)
        
    genre_vinyl = str(row.get(colonne_genre, '')).strip()
    if genre_vinyl in ['nan', '']: 
        genre_vinyl = "N/C"
    else:
        liste_genres_uniques.add(genre_vinyl.upper())

    annee_str = str(row.get('Année', '')).strip()
    if annee_str == 'nan': annee_str = ""

    viny_data = {
        "id": str(row.get('N°', index)),
        "type": valeur_type,
        "year": annee_str,
        "country": str(row.get('Pays', '')),
        "genre": genre_vinyl,
        "artist": artiste,
        "titleA": titre_a,
        "bpmA": bpm_a,
        "durationA": duree_a,
        "titleB": titre_b,
        "bpmB": bpm_b,
        "durationB": duree_b,
        "qte": quantite,
        "qte_vente": qte_vente,
        "a_vendre": est_a_vendre,
        "label": str(row.get('Préssage / Labels', '')),
        "url": str(lien_discogs),
        "pochette": chemin_pochette,
        "prix": prix_affiche,
        "comment": str(row.get('Prix Haut - Commentaires', '')),
        "isNew": est_nouveaute
    }
    
    nouveau_cache[hash_ligne] = viny_data
    collection.append(viny_data)

try:
    with open(fichier_cache, 'w', encoding='utf-8') as f:
        json.dump(nouveau_cache, f, ensure_ascii=False, indent=4)
    print(f"⚡ Mémoire cache synchronisée. Nouveaux disques traités : {compteur_api}")
except Exception as e:
    print(f"⚠️ Impossible de sauvegarder le cache : {e}")

json_data = json.dumps(collection, ensure_ascii=False)
genres_tries = sorted(list(liste_genres_uniques))
json_genres = json.dumps(genres_tries, ensure_ascii=False)
types_tries = sorted(list(liste_types_uniques))
json_types = json.dumps(types_tries, ensure_ascii=False)


# =====================================================================
# TRAITEMENT DU FICHIER WANTED
# =====================================================================
wanted_collection = []
if os.path.exists(nom_fichier_wanted):
    try:
        df_wanted = pd.read_excel(nom_fichier_wanted)
        for index, row in df_wanted.iterrows():
            valeur_colonne_c = row.iloc[2] if len(row) > 2 else None
            if pd.isna(valeur_colonne_c) or str(valeur_colonne_c).strip() == "" or str(valeur_colonne_c).lower() == "nan":
                if len(row) > 0 and not pd.isna(row.iloc[0]):
                    chaine_artiste_titre = str(row.iloc[0]).strip()
                    if " - " in chaine_artiste_titre:
                        parts = chaine_artiste_titre.split(" - ", 1)
                        artiste_w = parts[0].strip()
                        titre_w = parts[1].strip()
                    else:
                        artiste_w = chaine_artiste_titre
                        titre_w = ""
                    com_w = str(row.iloc[3]).strip() if len(row) > 3 and not pd.isna(row.iloc[3]) else ""
                    lien_w = str(row.iloc[5]).strip() if len(row) > 5 and not pd.isna(row.iloc[5]) else "#"
                    
                    hash_wanted = hashlib.md5((artiste_w + titre_w + lien_w).encode('utf-8')).hexdigest()
                    id_discogs_w = extraire_id_discogs(lien_w)
                    chemin_local_w = f"pochettes/{id_discogs_w}.jpg" if id_discogs_w else None

                    if chemin_local_w and os.path.exists(chemin_local_w) and os.path.getsize(chemin_local_w) > 0:
                        pochette_w = chemin_local_w
                    elif hash_wanted in cache_donnees and cache_donnees[hash_wanted].get('pochette') not in [None, "", "pochettes/placeholder.png"]:
                        pochette_w = cache_donnees[hash_wanted].get('pochette')
                    else:
                        pochette_w = telecharger_pochette(id_discogs_w, artiste_w, titre_w)
                    
                    wanted_collection.append({
                        "artist": artiste_w,
                        "title": titre_w,
                        "comment": com_w,
                        "url": lien_w,
                        "pochette": pochette_w
                    })
    except Exception as e:
        print(f"⚠️ Erreur lors de la lecture du fichier Wanted : {e}")

json_wanted_data = json.dumps(wanted_collection, ensure_ascii=False)


# =====================================================================
# SQUELETTE HTML : PAGE PRINCIPALE (INDEX.HTML)
# =====================================================================
html_debut = """<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <title>Ma Collection de Vinyles - Discogs Style</title>
    <style>
        :root { --discogs-black: #111111; --discogs-yellow: #f5c518; --purple-main: #8b5cf6; --light-bg: #f8f9fa; --border-color: #e5e7eb; --text-muted: #6b7280; }
        * { box-sizing: border-box; margin: 0; padding: 0; font-family: sans-serif; }
        body { background-color: var(--light-bg); color: var(--discogs-black); padding-bottom: 50px; }
        header { background-color: var(--discogs-black); color: white; padding: 20px; border-bottom: 4px solid var(--discogs-yellow); position: relative; display: flex; align-items: center; justify-content: center; }
        header h1 { font-size: 24px; }
        .global-counter { position: absolute; left: 20px; background: rgba(255, 255, 255, 0.1); border: 1px solid rgba(255, 255, 255, 0.2); padding: 6px 14px; border-radius: 6px; font-size: 14px; font-weight: bold; color: #ffffff; }
        .global-counter span { color: var(--discogs-yellow); font-size: 16px; margin-left: 5px; }
        .sticky-wrapper { position: -webkit-sticky; position: sticky; top: 0; z-index: 100; background-color: var(--light-bg); padding-top: 15px; padding-bottom: 10px; border-bottom: 1px solid var(--border-color); box-shadow: 0 4px 6px -1px rgba(0,0,0,0.05); }
        .container { max-width: 1350px; margin: 0 auto; padding: 0 15px; }
        
        .search-container { background: white; padding: 20px; border-radius: 8px; border: 1px solid var(--border-color); box-shadow: 0 2px 4px rgba(0,0,0,0.02); }
        .search-row-wrapper { display: flex; gap: 10px; align-items: center; width: 100%; }
        
        .search-box-container { position: relative; flex-grow: 1; }
        .search-box { width: 100%; padding: 12px 40px 12px 12px; font-size: 16px; border: 2px solid var(--border-color); border-radius: 6px; outline: none; }
        
        .clear-search-btn { position: absolute; right: 12px; top: 50%; transform: translateY(-50%); background: none; border: none; font-size: 16px; color: #aaa; cursor: pointer; display: none; }
        .clear-search-btn:hover { color: #555; }
        
        .mixtape-btn { background-color: var(--purple-main); color: white; border: 2px solid var(--purple-main); padding: 11px 20px; font-size: 15px; font-weight: bold; border-radius: 6px; cursor: pointer; text-decoration: none; text-align: center; white-space: nowrap; transition: all 0.2s ease; }
        .mixtape-btn:hover { background-color: #7c3aed; border-color: #7c3aed; }
        .wanted-btn { background-color: var(--discogs-black); color: var(--discogs-yellow); border: 2px solid var(--discogs-black); padding: 11px 20px; font-size: 15px; font-weight: bold; border-radius: 6px; cursor: pointer; text-decoration: none; text-align: center; white-space: nowrap; transition: all 0.2s ease; }
        .wanted-btn:hover { background-color: var(--discogs-yellow); color: var(--discogs-black); }
        .sale-btn { background-color: #e11d48; color: white; border: 2px solid #e11d48; padding: 11px 20px; font-size: 15px; font-weight: bold; border-radius: 6px; cursor: pointer; text-decoration: none; text-align: center; white-space: nowrap; transition: all 0.2s ease; }
        .sale-btn:hover { background-color: #be123c; border-color: #be123c; }

        .pdf-dropdown { position: relative; display: inline-block; }
        .pdf-btn { background-color: #0284c7; color: white; border: 2px solid #0284c7; padding: 11px 20px; font-size: 15px; font-weight: bold; border-radius: 6px; cursor: pointer; white-space: nowrap; transition: all 0.2s ease; }
        .pdf-btn:hover { background-color: #0369a1; border-color: #0369a1; }
        .pdf-menu { position: absolute; top: 100%; right: 0; background: white; border: 1px solid var(--border-color); border-radius: 6px; width: 230px; box-shadow: 0 10px 15px -3px rgba(0,0,0,0.15); display: none; z-index: 1000; margin-top: 5px; overflow: hidden; }
        .pdf-menu.show { display: block; }
        .pdf-option { display: block; width: 100%; text-align: left; padding: 10px 14px; font-size: 13px; font-weight: 600; color: var(--discogs-black); background: white; border: none; border-bottom: 1px solid var(--border-color); cursor: pointer; text-decoration: none; }
        .pdf-option:last-child { border-bottom: none; }
        .pdf-option:hover { background-color: #f3f4f6; }

        .navigation-filters { display: flex; flex-direction: column; gap: 12px; padding-top: 10px; border-top: 1px dashed var(--border-color); margin-top: 15px; }
        .filter-row { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
        .filter-label { font-size: 13px; font-weight: bold; color: var(--text-muted); text-transform: uppercase; min-width: 90px; }
        .nav-btn { background: white; border: 1px solid var(--border-color); padding: 6px 12px; font-size: 14px; font-weight: 600; border-radius: 4px; cursor: pointer; text-transform: capitalize; }
        .nav-btn.active { background: var(--discogs-yellow); color: var(--discogs-black); border-color: var(--discogs-yellow); }
        
        .btn-news { background: #10b981; color: white; border-color: #10b981; }
        .btn-news:hover { background: #059669; color: white; border-color: #059669; }
        .btn-news.active { background: #047857; color: white; border-color: #047857; font-weight: bold; box-shadow: inset 0 2px 4px rgba(0,0,0,0.2); }

        .custom-dropdown { position: relative; display: inline-block; }
        .dropdown-trigger { background: white; border: 1px solid var(--border-color); padding: 6px 16px; font-size: 14px; font-weight: 600; border-radius: 4px; cursor: pointer; min-width: 220px; text-align: left; display: flex; justify-content: space-between; align-items: center; }
        .dropdown-trigger.active { background: var(--discogs-yellow); color: var(--discogs-black); border-color: var(--discogs-yellow); }
        .dropdown-menu { position: absolute; top: 100%; left: 0; background: white; border: 1px solid var(--border-color); border-radius: 4px; width: 280px; max-height: 350px; overflow-y: auto; box-shadow: 0 10px 15px -3px rgba(0,0,0,0.1); display: none; z-index: 999; margin-top: 4px; padding: 8px; }
        .dropdown-menu.show { display: block; }
        .genre-search-inside { width: 100%; padding: 8px; font-size: 13px; border: 1px solid var(--border-color); border-radius: 4px; outline: none; margin-bottom: 8px; }
        .genre-option { padding: 6px 10px; font-size: 13px; font-weight: 600; cursor: pointer; border-radius: 3px; display: flex; justify-content: space-between; }
        .genre-option:hover { background-color: #f3f4f6; color: var(--discogs-black); }
        .genre-option.all-option { color: #dc2626; border-bottom: 1px solid var(--border-color); margin-bottom: 5px; padding-bottom: 8px; }

        .vinyl-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(190px, 1fr)); gap: 15px; margin-top: 20px; }
        .vinyl-card { background: white; border: 1px solid var(--border-color); border-radius: 6px; overflow: hidden; display: flex; flex-direction: column; box-shadow: 0 3px 5px rgba(0,0,0,0.02); position: relative; }
        
        .badge-qte { position: absolute; top: 8px; left: 8px; background: linear-gradient(135deg, #ffe600, #ffb300); color: #111111; font-size: 13px; font-weight: 800; width: 28px; height: 28px; border-radius: 50%; display: flex; align-items: center; justify-content: center; border: 2px solid #ffffff; box-shadow: 0 4px 8px rgba(0,0,0,0.3); z-index: 10; }
        .badge-prix { position: absolute; top: 8px; right: 8px; background: #e11d48; color: #ffffff; font-size: 11px; font-weight: 800; padding: 4px 8px; border-radius: 12px; border: 2px solid #ffffff; box-shadow: 0 4px 8px rgba(0,0,0,0.3); z-index: 10; }
        .badge-vinyl-new { position: absolute; bottom: 8px; right: 8px; background: #111111; color: #ffffff; font-size: 9px; font-weight: 900; letter-spacing: 0.5px; width: 34px; height: 34px; border-radius: 50%; display: flex; align-items: center; justify-content: center; border: 1px dashed rgba(255,255,255,0.3); box-shadow: 0 4px 8px rgba(0,0,0,0.4), inset 0 0 0 4px #111111, inset 0 0 0 5px #f5c518; z-index: 10; text-shadow: 1px 1px 2px rgba(0,0,0,0.8); }

        .cover-wrapper { aspect-ratio: 1; background: #222; display: flex; align-items: center; justify-content: center; position: relative; border-bottom: 1px solid var(--border-color); overflow: hidden; }
        .cover-image { width: 100%; height: 100%; object-fit: cover; }
        .cover-placeholder { color: #777; font-size: 11px; font-weight: bold; padding: 10px; text-align: center; text-transform: uppercase; }
        .vinyl-details { padding: 10px; flex-grow: 1; display: flex; flex-direction: column; justify-content: space-between; }
        .tag-type { align-self: flex-start; font-size: 9px; font-weight: 700; text-transform: uppercase; padding: 1px 4px; border-radius: 2px; background: #e2d9f3; color: #432874; margin-bottom: 6px; }
        .vinyl-artist { font-size: 13px; font-weight: 700; text-transform: uppercase; line-height: 1.2; margin-bottom: 4px; }
        .meta-info { font-size: 11px; color: var(--text-muted); margin-bottom: 3px; line-height: 1.3; }
        .tracks-block { border-top: 1px solid var(--border-color); margin-top: 6px; padding-top: 6px; }
        .track-a { font-size: 11px; color: #111111; margin-bottom: 3px; line-height: 1.2; }
        .track-b { font-size: 11px; color: #111111; line-height: 1.2; }
        .bpm-tag { background: #e0f2fe; color: #0369a1; padding: 1px 4px; border-radius: 3px; font-size: 10px; font-weight: bold; }
        .discogs-link { display: inline-block; margin-top: 10px; width: 100%; text-align: center; background-color: var(--discogs-black); color: white; text-decoration: none; padding: 6px; font-size: 11px; font-weight: 600; border-radius: 4px; }
        .discogs-link:hover { background-color: var(--discogs-yellow); color: var(--discogs-black); transform: scale(1.02); }
        .scroll-to-top { position: fixed; bottom: 25px; right: 25px; background-color: var(--discogs-black); color: white; border: 2px solid var(--discogs-yellow); width: 45px; height: 45px; border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 20px; cursor: pointer; box-shadow: 0 4px 10px rgba(0,0,0,0.3); z-index: 1000; opacity: 0; visibility: hidden; transition: all 0.3s ease; }
        .scroll-to-top.visible { opacity: 1; visibility: visible; }
        .scroll-to-top:hover { background-color: var(--discogs-yellow); color: var(--discogs-black); transform: scale(1.1); }

        @media print {
            @page { size: A4 portrait; margin: 12mm 7mm 7mm 7mm; }
            body { background: white !important; padding-bottom: 0 !important; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
            header, .sticky-wrapper, .scroll-to-top, .discogs-link, .global-counter { display: none !important; }
            .container { max-width: 100% !important; padding: 0 !important; margin-top: 0 !important; }
            .container > div:first-child { display: none !important; }
            .vinyl-grid { grid-template-columns: repeat(5, 1fr) !important; gap: 5px !important; margin-top: 2mm !important; }
            .vinyl-card { break-inside: avoid; page-break-inside: avoid; border: 1px solid #ccc !important; box-shadow: none !important; height: 64.5mm; overflow: hidden; }
            .cover-wrapper { aspect-ratio: auto !important; height: 32mm !important; }
            .vinyl-details { padding: 4px !important; }
            .tag-type { font-size: 6.5px !important; margin-bottom: 1px !important; padding: 0 3px !important; }
            .vinyl-artist { font-size: 8.5px !important; margin-bottom: 1px !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
            .meta-info { font-size: 7px !important; margin-bottom: 1px !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
            .tracks-block { margin-top: 2px !important; padding-top: 2px !important; }
            .track-a, .track-b { font-size: 7.5px !important; line-height: 1.1 !important; margin-bottom: 1px !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
            .bpm-tag { font-size: 7px !important; padding: 0 2px !important; }
            .badge-qte { width: 18px !important; height: 18px !important; font-size: 9px !important; top: 3px !important; left: 3px !important; }
            .badge-prix { font-size: 8px !important; padding: 1px 4px !important; top: 3px !important; right: 3px !important; }
            .badge-vinyl-new { width: 20px !important; height: 20px !important; font-size: 6.5px !important; bottom: 3px !important; right: 3px !important; }
        }

        @media (max-width: 768px) { header { flex-direction: column; gap: 10px; text-align: center; } .global-counter { position: static; margin-bottom: 5px; } .search-row-wrapper { flex-direction: column; gap: 10px; } .mixtape-btn, .wanted-btn, .sale-btn, .pdf-dropdown, .pdf-btn { width: 100%; } }
    </style>
</head>
<body>
    <header>
        <div class="global-counter">Total collection : <span id="totalCounter">0</span></div>
        <h1>Ma Collection de Vinyles</h1>
    </header>
    <div class="sticky-wrapper">
        <div class="container">
            <div class="search-container">
                <div class="search-row-wrapper">
                    <div class="search-box-container">
                        <input type="text" id="searchBox" class="search-box" placeholder="Rechercher un artiste, un titre, un BPM...">
                        <button id="clearSearch" class="clear-search-btn" title="Effacer la recherche">✖</button>
                    </div>
                    <a href="Mixtape.html" class="mixtape-btn">🎧 Mixtapes ➔</a>
                    <a href="Vente.html" class="sale-btn">🏷️ À vendre ➔</a>
                    <a href="Wanted.html" class="wanted-btn">Wanted ➔</a>
                    <div class="pdf-dropdown">
                        <button id="pdfMenuBtn" class="pdf-btn">📄 Export PDF ▼</button>
                        <div id="pdfMenuContent" class="pdf-menu">
                            <button class="pdf-option" onclick="imprimerPageActuelle()">💿 Ma Collection (affichée)</button>
                            <a href="Vente.html?print=1" target="_blank" class="pdf-option">🏷️ Disques à Vendre</a>
                            <a href="Wanted.html?print=1" target="_blank" class="pdf-option">🎯 Liste Wanted</a>
                        </div>
                    </div>
                </div>
                <div class="navigation-filters">
                    <div class="filter-row" id="typeButtonsContainer">
                        <span class="filter-label">Type :</span>
                        <button class="nav-btn type-filter active" data-type="ALL">Tous</button>
                    </div>
                    <div class="filter-row">
                        <span class="filter-label">Genre :</span>
                        <div class="custom-dropdown" style="margin-right: 8px;">
                            <button id="dropdownBtn" class="dropdown-trigger">
                                <span id="dropdownLabel">Tous les genres</span>
                                <span>▼</span>
                            </button>
                            <div id="dropdownContent" class="dropdown-menu">
                                <input type="text" id="genreSearchInside" class="genre-search-inside" placeholder="🔍 Rechercher un genre...">
                                <div class="genre-option all-option" data-genre="ALL">❌ Tous les genres</div>
                                <div id="optionsContainer"></div>
                            </div>
                        </div>
                        <button id="newsFilterBtn" class="nav-btn btn-news" data-news="OFF">✨ Nouveautés</button>
                    </div>
                    <div class="filter-row">
                        <span class="filter-label">Alphabet :</span>
                        <button class="nav-btn alpha-filter active" data-alpha="ALL">Tous</button>
                        <div id="alphabetContainer" style="display:inline-flex; flex-wrap:wrap; gap:4px;"></div>
                    </div>
                </div>
            </div>
        </div>
    </div>
    <div class="container" style="margin-top: 20px;">
        <div style="margin-bottom:15px; font-size:14px; color:var(--text-muted);">Disques affichés : <span id="recordCount">0</span></div>
        <div class="vinyl-grid" id="vinylGrid"></div>
    </div>
    <button class="scroll-to-top" id="scrollTopBtn" title="Retour en haut">▲</button>
    <script>
"""

html_fin = f"""
        const totalCollectionStr = "{total_vinyles}";
        const vinylData = {json_data};
        const genresAuto = {json_genres};
        const typesAuto = {json_types};

        let currentType = "ALL";
        let currentGenre = "ALL";
        let currentAlpha = "ALL";
        let currentSearch = "";
        let insideGenreSearch = "";
        let filterOnlyNews = false;

        document.getElementById('totalCounter').textContent = totalCollectionStr;

        const typeButtonsContainer = document.getElementById('typeButtonsContainer');
        typesAuto.forEach(t => {{
            const btn = document.createElement('button');
            btn.className = 'nav-btn type-filter';
            btn.dataset.type = t;
            btn.textContent = t.toLowerCase();
            typeButtonsContainer.appendChild(btn);
        }});

        const alphabetContainer = document.getElementById('alphabetContainer');
        "ABCDEFGHIJKLMNOPQRSTUVWXYZ#".split("").forEach(lettre => {{
            const btn = document.createElement('button');
            btn.className = 'nav-btn alpha-filter';
            btn.dataset.alpha = lettre;
            btn.textContent = lettre;
            alphabetContainer.appendChild(btn);
        }});

        function buildGenreMenu() {{
            const container = document.getElementById('optionsContainer');
            container.innerHTML = "";
            genresAuto.forEach(g => {{
                if (insideGenreSearch && !g.toLowerCase().includes(insideGenreSearch)) return;
                const div = document.createElement('div');
                div.className = `genre-option ${{currentGenre === g ? 'active' : ''}}`;
                div.dataset.genre = g;
                div.textContent = g.toLowerCase();
                container.appendChild(div);
            }});
        }}

        function renderGrid() {{
            let filtered = vinylData.filter(item => {{
                const matchesType = (currentType === "ALL" || item.type === currentType);
                const matchesGenre = (currentGenre === "ALL" || (item.genre && item.genre.toUpperCase() === currentGenre));
                const matchesNews = (!filterOnlyNews || item.isNew === true);
                
                let matchesAlpha = true;
                if (currentAlpha !== "ALL") {{
                    const firstChar = item.artist ? item.artist.trim().charAt(0).toUpperCase() : "";
                    if (currentAlpha === "#") {{
                        matchesAlpha = !/[A-Z]/.test(firstChar);
                    }} else {{
                        matchesAlpha = (firstChar === currentAlpha);
                    }}
                }}

                const matchesSearch = !currentSearch || 
                    (item.artist && item.artist.toLowerCase().includes(currentSearch)) ||
                    (item.titleA && item.titleA.toLowerCase().includes(currentSearch)) ||
                    (item.titleB && item.titleB.toLowerCase().includes(currentSearch)) ||
                    (item.bpmA && item.bpmA.toString().includes(currentSearch)) ||
                    (item.bpmB && item.bpmB.toString().includes(currentSearch)) ||
                    (item.country && item.country.toLowerCase().includes(currentSearch)) ||
                    (item.label && item.label.toLowerCase().includes(currentSearch)) ||
                    (item.year && item.year.toString().includes(currentSearch));

                return matchesType && matchesGenre && matchesNews && matchesAlpha && matchesSearch;
            }});

            document.getElementById('recordCount').textContent = filtered.length;
            
            const grid = document.getElementById('vinylGrid');
            grid.innerHTML = filtered.map(item => {{
                const badgePrix = item.prix ? `<div class="badge-prix">${{item.prix}}</div>` : '';
                const badgeQte = item.qte > 1 ? `<div class="badge-qte">${{item.qte}}</div>` : '';
                const badgeNewVinyl = item.isNew ? `<div class="badge-vinyl-new" title="Dernière trouvaille !">NEW</div>` : '';
                
                const imgTag = (item.pochette && item.pochette !== "pochettes/placeholder.png")
                    ? `<img class="cover-image" src="${{item.pochette}}" alt="Pochette" loading="lazy">`
                    : `<div class="cover-placeholder">💿 ${{item.genre || 'VINYL'}}</div>`;

                const linkTag = (item.url && item.url !== '#')
                    ? `<a href="${{item.url}}" target="_blank" class="discogs-link">VOIR SUR DISCOGS</a>`
                    : '';

                const bpmAStr = item.bpmA ? `<span class="bpm-tag">${{item.bpmA}} BPM</span>` : '';
                const bpmBStr = item.bpmB ? `<span class="bpm-tag">${{item.bpmB}} BPM</span>` : '';

                return `
                    <div class="vinyl-card">
                        ${{badgeQte}}
                        ${{badgePrix}}
                        <div class="cover-wrapper">
                            ${{imgTag}}
                            ${{badgeNewVinyl}}
                        </div>
                        <div class="vinyl-details">
                            <div>
                                <div class="tag-type">${{item.type || 'SINGLE'}}</div>
                                <div class="vinyl-artist">${{item.artist || 'ARTISTE INCONNU'}}</div>
                                <div class="meta-info">${{item.year ? item.year : ''}}${{item.country ? ' • ' + item.country : ''}}</div>
                                <div class="meta-info" style="font-style:italic; color:#4b5563;">${{item.label || ''}}</div>
                                
                                <div class="tracks-block">
                                    <div class="track-a"><strong>A:</strong> ${{item.titleA || 'N/C'}} ${{item.durationA ? '['+item.durationA+']' : ''}} ${{bpmAStr}}</div>
                                    ${{item.titleB ? `<div class="track-b"><strong>B:</strong> ${{item.titleB}} ${{item.durationB ? '['+item.durationB+']' : ''}} ${{bpmBStr}}</div>` : ''}}
                                </div>
                            </div>
                            ${{linkTag}}
                        </div>
                    </div>
                `;
            }}).join('');
        }}

        document.getElementById('searchBox').addEventListener('input', (e) => {{
            currentSearch = e.target.value.toLowerCase().trim();
            document.getElementById('clearSearch').style.display = currentSearch ? 'block' : 'none';
            renderGrid();
        }});

        document.getElementById('clearSearch').addEventListener('click', () => {{
            const sb = document.getElementById('searchBox');
            sb.value = "";
            currentSearch = "";
            document.getElementById('clearSearch').style.display = 'none';
            sb.focus();
            renderGrid();
        }});

        const newsBtn = document.getElementById('newsFilterBtn');
        newsBtn.addEventListener('click', () => {{
            filterOnlyNews = !filterOnlyNews;
            newsBtn.classList.toggle('active', filterOnlyNews);
            renderGrid();
        }});

        document.addEventListener('click', (e) => {{
            if (e.target.classList.contains('type-filter')) {{
                document.querySelectorAll('.type-filter').forEach(b => b.classList.remove('active'));
                e.target.classList.add('active');
                currentType = e.target.dataset.type;
                renderGrid();
            }}
            if (e.target.classList.contains('alpha-filter')) {{
                document.querySelectorAll('.alpha-filter').forEach(b => b.classList.remove('active'));
                e.target.classList.add('active');
                currentAlpha = e.target.dataset.alpha;
                renderGrid();
            }}
            if (e.target.classList.contains('genre-option')) {{
                currentGenre = e.target.dataset.genre;
                document.getElementById('dropdownLabel').textContent = currentGenre === "ALL" ? "Tous les genres" : currentGenre.toLowerCase();
                document.getElementById('dropdownBtn').classList.toggle('active', currentGenre !== "ALL");
                document.getElementById('dropdownContent').classList.remove('show');
                renderGrid();
            }}
        }});

        const dropdownBtn = document.getElementById('dropdownBtn');
        const dropdownContent = document.getElementById('dropdownContent');
        dropdownBtn.addEventListener('click', (e) => {{
            e.stopPropagation();
            dropdownContent.classList.toggle('show');
        }});

        document.addEventListener('click', (e) => {{
            if (!dropdownContent.contains(e.target) && !dropdownBtn.contains(e.target)) {{
                dropdownContent.classList.remove('show');
            }}
        }});

        document.getElementById('genreSearchInside').addEventListener('input', (e) => {{
            insideGenreSearch = e.target.value.toLowerCase().trim();
            buildGenreMenu();
        }});

        const pdfMenuBtn = document.getElementById('pdfMenuBtn');
        const pdfMenuContent = document.getElementById('pdfMenuContent');
        pdfMenuBtn.addEventListener('click', (e) => {{
            e.stopPropagation();
            pdfMenuContent.classList.toggle('show');
        }});

        document.addEventListener('click', (e) => {{
            if (!pdfMenuContent.contains(e.target) && !pdfMenuBtn.contains(e.target)) {{
                pdfMenuContent.classList.remove('show');
            }}
        }});

        function imprimerPageActuelle() {{
            pdfMenuContent.classList.remove('show');
            document.querySelectorAll('img[loading="lazy"]').forEach(img => img.removeAttribute('loading'));
            setTimeout(() => window.print(), 300);
        }}

        const scrollTopBtn = document.getElementById('scrollTopBtn');
        window.addEventListener('scroll', () => {{
            if (window.scrollY > 300) {{
                scrollTopBtn.classList.add('visible');
            }} else {{
                scrollTopBtn.classList.remove('visible');
            }}
        }});

        scrollTopBtn.addEventListener('click', () => {{
            window.scrollTo({{ top: 0, behavior: 'smooth' }});
        }});

        buildGenreMenu();
        renderGrid();
    </script>
</body>
</html>
"""

try:
    with open("index.html", "w", encoding="utf-8") as f:
        f.write(html_debut + html_fin)
    print("✅ Page web principale générée avec succès : index.html")
except Exception as e:
    print(f"❌ Erreur lors de la création de index.html : {e}")


# =====================================================================
# GENERATION DE LA PAGE MIXTAPE.HTML (STUDIO DE SELECTION & PREPARATION)
# =====================================================================
html_mixtape = """<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <title>Studio Mixtape - Préparation de Playlist</title>
    <style>
        :root { --discogs-black: #111111; --discogs-yellow: #f5c518; --purple-main: #8b5cf6; --light-bg: #f8f9fa; --border-color: #e5e7eb; --text-muted: #6b7280; }
        * { box-sizing: border-box; margin: 0; padding: 0; font-family: sans-serif; }
        body { background-color: var(--light-bg); color: var(--discogs-black); padding-bottom: 50px; }
        
        header { background-color: var(--discogs-black); color: white; padding: 20px; border-bottom: 4px solid var(--purple-main); position: relative; display: flex; align-items: center; justify-content: center; }
        header h1 { font-size: 24px; color: #ffffff; }
        
        .sticky-wrapper { position: -webkit-sticky; position: sticky; top: 0; z-index: 100; background-color: var(--light-bg); padding-top: 15px; padding-bottom: 10px; border-bottom: 1px solid var(--border-color); box-shadow: 0 4px 6px -1px rgba(0,0,0,0.05); }
        .container { max-width: 1400px; margin: 0 auto; padding: 0 15px; }
        
        .top-row { display: flex; gap: 10px; align-items: center; margin-bottom: 15px; flex-wrap: wrap; }
        .back-btn { background-color: var(--discogs-black); color: white; border: 2px solid var(--discogs-black); padding: 10px 18px; font-size: 14px; font-weight: bold; border-radius: 6px; cursor: pointer; text-decoration: none; text-align: center; white-space: nowrap; }
        .back-btn:hover { background-color: var(--discogs-yellow); color: var(--discogs-black); }
        
        .mixtape-controls { background: white; padding: 15px; border-radius: 8px; border: 1px solid var(--border-color); flex-grow: 1; display: flex; gap: 10px; align-items: center; flex-wrap: wrap; }
        .select-mixtape { padding: 9px 12px; font-size: 14px; border: 1px solid var(--border-color); border-radius: 6px; outline: none; font-weight: bold; min-width: 180px; }
        .input-new-mixtape { padding: 9px 12px; font-size: 14px; border: 1px solid var(--border-color); border-radius: 6px; outline: none; width: 180px; }
        .btn-action { background: var(--purple-main); color: white; border: none; padding: 9px 16px; font-size: 14px; font-weight: bold; border-radius: 6px; cursor: pointer; }
        .btn-action:hover { background: #7c3aed; }
        .btn-secondary { background: #4b5563; color: white; border: none; padding: 9px 14px; font-size: 13px; font-weight: bold; border-radius: 6px; cursor: pointer; }
        .btn-secondary:hover { background: #374151; }
        .btn-danger { background: #ef4444; color: white; border: none; padding: 9px 14px; font-size: 14px; font-weight: bold; border-radius: 6px; cursor: pointer; }
        .btn-danger:hover { background: #dc2626; }

        .search-grid-filter { background: white; padding: 15px; border-radius: 8px; border: 1px solid var(--border-color); display: flex; flex-wrap: wrap; gap: 10px; align-items: center; margin-top: 10px; }
        .filter-input { padding: 8px 12px; font-size: 13px; border: 1px solid var(--border-color); border-radius: 4px; outline: none; }
        .filter-input.bpm { width: 90px; }

        .nav-btn { background: white; border: 1px solid var(--border-color); padding: 6px 12px; font-size: 13px; font-weight: 600; border-radius: 4px; cursor: pointer; text-transform: capitalize; }
        .nav-btn.active { background: var(--discogs-yellow); color: var(--discogs-black); border-color: var(--discogs-yellow); }

        .main-layout { display: grid; grid-template-columns: 1fr 380px; gap: 20px; margin-top: 20px; }
        
        .vinyl-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(210px, 1fr)); gap: 15px; }
        .vinyl-card { background: white; border: 1px solid var(--border-color); border-radius: 6px; overflow: hidden; display: flex; flex-direction: column; box-shadow: 0 2px 4px rgba(0,0,0,0.02); position: relative; }
        .cover-wrapper { aspect-ratio: 1; background: #222; position: relative; overflow: hidden; border-bottom: 1px solid var(--border-color); }
        .cover-image { width: 100%; height: 100%; object-fit: cover; }
        .vinyl-details { padding: 10px; flex-grow: 1; display: flex; flex-direction: column; justify-content: space-between; }
        .vinyl-artist { font-size: 13px; font-weight: 700; text-transform: uppercase; margin-bottom: 4px; }
        .meta-info { font-size: 11px; color: var(--text-muted); margin-bottom: 4px; }
        
        .track-item { background: #f9fafb; border: 1px solid var(--border-color); padding: 6px 8px; border-radius: 4px; margin-top: 4px; display: flex; justify-content: space-between; align-items: center; font-size: 11px; }
        .track-item strong { font-size: 11px; color: #111; }
        .btn-add-track { background: #10b981; color: white; border: none; padding: 4px 8px; font-size: 10px; font-weight: bold; border-radius: 3px; cursor: pointer; margin-left: 4px; }
        .btn-add-track:hover { background: #059669; }
        
        .mixtape-panel { background: white; border: 2px solid var(--purple-main); border-radius: 8px; padding: 15px; position: -webkit-sticky; position: sticky; top: 160px; height: calc(100vh - 180px); display: flex; flex-direction: column; }
        .mixtape-panel h2 { font-size: 16px; margin-bottom: 5px; color: var(--purple-main); border-bottom: 2px solid var(--purple-main); padding-bottom: 6px; display: flex; justify-content: space-between; align-items: center; }
        .mixtape-count { font-size: 13px; color: var(--text-muted); font-weight: normal; }
        .mixtape-list { flex-grow: 1; overflow-y: auto; margin-top: 10px; padding-right: 5px; display: flex; flex-direction: column; gap: 8px; }
        
        .playlist-card { background: #f3f4f6; border: 1px solid var(--border-color); border-radius: 6px; padding: 8px; display: flex; gap: 10px; align-items: center; position: relative; }
        .playlist-thumb { width: 42px; height: 42px; object-fit: cover; border-radius: 4px; flex-shrink: 0; background: #222; }
        .playlist-info { flex-grow: 1; overflow: hidden; }
        .playlist-artist { font-size: 11px; font-weight: bold; text-transform: uppercase; white-space: nowrap; text-overflow: ellipsis; overflow: hidden; }
        .playlist-title { font-size: 11px; color: #374151; white-space: nowrap; text-overflow: ellipsis; overflow: hidden; }
        .playlist-bpm { font-size: 10px; background: #e0f2fe; color: #0369a1; font-weight: bold; padding: 1px 4px; border-radius: 3px; display: inline-block; margin-top: 2px; }
        .btn-remove-track { background: none; border: none; color: #ef4444; font-weight: bold; font-size: 14px; cursor: pointer; padding: 2px 6px; }

        .panel-footer-actions { margin-top: 10px; padding-top: 10px; border-top: 1px dashed var(--border-color); display: flex; gap: 8px; flex-wrap: wrap; }

        .fullscreen-modal { display: none; position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: #ffffff; z-index: 99999; padding: 20px; overflow-y: auto; }
        .fullscreen-content { max-width: 800px; margin: 0 auto; }
        .fullscreen-header { display: flex; justify-content: space-between; align-items: center; border-bottom: 3px solid var(--purple-main); padding-bottom: 12px; margin-bottom: 20px; }
        .fs-track-card { display: flex; align-items: center; gap: 15px; background: #f9fafb; border: 1px solid var(--border-color); padding: 12px 15px; border-radius: 8px; margin-bottom: 8px; }
        .fs-track-thumb { width: 55px; height: 55px; object-fit: cover; border-radius: 6px; background: #222; flex-shrink: 0; }
    </style>
</head>
<body>
    <header>
        <h1>🎧 Studio Mixtape & Playlists</h1>
    </header>

    <div class="sticky-wrapper">
        <div class="container">
            <div class="top-row">
                <a href="index.html" class="back-btn">⬅ Retour à la collection</a>
                <div class="mixtape-controls">
                    <label style="font-size:13px; font-weight:bold;">Mixtape :</label>
                    <select id="mixtapeSelect" class="select-mixtape" onchange="changerMixtapeActive()"></select>
                    
                    <input type="text" id="newMixtapeInput" class="input-new-mixtape" placeholder="Nom Ex: Disco 1">
                    <button class="btn-action" onclick="creerNouvelleMixtape()">+ Créer</button>
                    <button class="btn-danger" onclick="supprimerMixtapeActive()" title="Supprimer la mixtape active">🗑️</button>
                </div>
            </div>

            <div class="search-grid-filter">
                <span style="font-size:12px; font-weight:bold; color:var(--text-muted); text-transform:uppercase;">Trier / Filtrer :</span>
                <input type="text" id="filterText" class="filter-input" placeholder="🔍 Artiste, Titre..." style="flex-grow:1;">
                <input type="number" id="filterYear" class="filter-input" placeholder="Année" style="width:90px;">
                <input type="number" id="filterBpmMin" class="filter-input bpm" placeholder="BPM Min">
                <input type="number" id="filterBpmMax" class="filter-input bpm" placeholder="BPM Max">
            </div>

            <div class="search-grid-filter" style="gap:6px; align-items:center;">
                <span style="font-size:12px; font-weight:bold; color:var(--text-muted); text-transform:uppercase; min-width:60px;">Genres :</span>
                <div id="genreButtonsContainer" style="display:inline-flex; flex-wrap:wrap; gap:4px;"></div>
            </div>
        </div>
    </div>

    <div class="container">
        <div class="main-layout">
            <div>
                <div style="margin-bottom:10px; font-size:13px; color:var(--text-muted);">Disques trouvés : <span id="recordCount">0</span></div>
                <div class="vinyl-grid" id="vinylGrid"></div>
            </div>

            <div class="mixtape-panel">
                <h2>
                    <span id="mixtapeTitleDisplay" style="cursor:pointer; text-decoration:underline dashed;" onclick="ouvrirVuePleinEcran()" title="Cliquer pour voir en plein écran">Mixtape</span> 
                    <span class="mixtape-count" id="mixtapeCountDisplay">(0 morceau)</span>
                    <button class="btn-secondary" style="padding:4px 8px; font-size:11px;" onclick="ouvrirVuePleinEcran()">📺 Vue Liste</button>
                </h2>
                <div class="mixtape-list" id="mixtapeList"></div>
                
                <div class="panel-footer-actions">
                    <button class="btn-secondary" onclick="exporterMixtapeActive()" style="flex-grow:1;">📥 Exporter Fichier</button>
                    <button class="btn-secondary" onclick="document.getElementById('importFileInput').click()">📤 Importer</button>
                    <input type="file" id="importFileInput" style="display:none;" accept=".json" onchange="importerMixtapeFichier(event)">
                    <button class="btn-secondary" onclick="copierMixtapePressePapier()" title="Copier tout sous forme de texte">📋 Copier</button>
                </div>
            </div>
        </div>
    </div>

    <div id="mixtapeFullscreenModal" class="fullscreen-modal">
        <div class="fullscreen-content">
            <div class="fullscreen-header">
                <h2 id="fsMixtapeTitle" style="font-size:20px; color:var(--purple-main);">Titre Mixtape</h2>
                <button class="btn-danger" onclick="fermerVuePleinEcran()" style="padding:8px 16px;">Fermer ✖</button>
            </div>
            <div id="fsMixtapeList"></div>
        </div>
    </div>

    <script>
        const vinylData = """ + json_data + """;
        const genresAuto = """ + json_genres + """;
        
        let selectedGenres = new Set();

        function formatDurationJS(val) {
            if (!val) return "";
            const s = String(val).trim();
            if (!s || s.toLowerCase() === "nan") return "";
            const m = s.match(/^0?(\\d+):(\\d{2}):00$/);
            if (m) return `${parseInt(m[1], 10)}:${m[2]}`;
            if (!s.includes("/")) {
                const m2 = s.match(/^0?(\\d+):(\\d{2})$/);
                if (m2) return `${parseInt(m2[1], 10)}:${m2[2]}`;
            }
            return s;
        }

        function nettoyerMixtapes(data) {
            const propre = {};
            if (!data || typeof data !== "object") return propre;
            Object.keys(data).forEach(key => {
                const liste = Array.isArray(data[key]) ? data[key] : [];
                propre[key] = liste.map(track => ({
                    ...track,
                    duration: formatDurationJS(track.duration)
                }));
            });
            return propre;
        }
        
        let mixtapes = nettoyerMixtapes(JSON.parse(localStorage.getItem('user_mixtapes')) || {
            "Mixtape Disco 1": []
        });
        let currentMixtapeKey = Object.keys(mixtapes)[0] || "Mixtape Disco 1";
        if (!mixtapes[currentMixtapeKey]) mixtapes[currentMixtapeKey] = [];

        function sauvegarderMixtapes() {
            localStorage.setItem('user_mixtapes', JSON.stringify(mixtapes));
        }

        function rafraichirSelecteur() {
            const select = document.getElementById('mixtapeSelect');
            select.innerHTML = "";
            Object.keys(mixtapes).forEach(key => {
                const opt = document.createElement('option');
                opt.value = key;
                opt.textContent = key;
                if (key === currentMixtapeKey) opt.selected = true;
                select.appendChild(opt);
            });
        }

        function changerMixtapeActive() {
            const select = document.getElementById('mixtapeSelect');
            currentMixtapeKey = select.value;
            renderMixtapePanel();
        }

        function creerNouvelleMixtape() {
            const input = document.getElementById('newMixtapeInput');
            const nomPerso = input.value.trim();
            if (!nomPerso) return alert("Veuillez saisir un nom pour votre mixtape !");
            
            const fullKey = "Mixtape " + nomPerso;
            if (mixtapes[fullKey]) return alert("Cette mixtape existe déjà !");
            
            mixtapes[fullKey] = [];
            currentMixtapeKey = fullKey;
            input.value = "";
            sauvegarderMixtapes();
            rafraichirSelecteur();
            renderMixtapePanel();
        }

        function supprimerMixtapeActive() {
            if (Object.keys(mixtapes).length <= 1) return alert("Vous devez conserver au moins une mixtape.");
            if (confirm(`Supprimer définitivement "${currentMixtapeKey}" ?`)) {
                delete mixtapes[currentMixtapeKey];
                currentMixtapeKey = Object.keys(mixtapes)[0];
                sauvegarderMixtapes();
                rafraichirSelecteur();
                renderMixtapePanel();
            }
        }

        function ajouterMorceau(vinylId, face) {
            const item = vinylData.find(v => v.id.toString() === vinylId.toString());
            if (!item) return;

            const isA = (face === 'A');
            const titre = isA ? item.titleA : item.titleB;
            const bpm = isA ? item.bpmA : item.bpmB;
            const duree = formatDurationJS(isA ? item.durationA : item.durationB);

            if (!titre) return alert("Morceau non disponible sur cette face.");

            const trackObj = {
                id: item.id + "_" + face + "_" + Date.now(),
                vinylId: item.id,
                artist: item.artist,
                title: titre,
                face: face,
                bpm: bpm,
                duration: duree,
                pochette: item.pochette,
                year: item.year,
                genre: item.genre
            };

            mixtapes[currentMixtapeKey].push(trackObj);
            sauvegarderMixtapes();
            renderMixtapePanel();
        }

        function retirerMorceau(trackUniqueId) {
            mixtapes[currentMixtapeKey] = mixtapes[currentMixtapeKey].filter(t => t.id !== trackUniqueId);
            sauvegarderMixtapes();
            renderMixtapePanel();
        }
        
        function deplacerMorceau(index, direction) {
            const currentList = mixtapes[currentMixtapeKey];
            const newIndex = index + direction;
            
            if (newIndex < 0 || newIndex >= currentList.length) return;
            
            const item = currentList.splice(index, 1)[0];
            currentList.splice(newIndex, 0, item);
            
            sauvegarderMixtapes();
            renderMixtapePanel();
        }

        function renderMixtapePanel() {
            document.getElementById('mixtapeTitleDisplay').textContent = currentMixtapeKey;
            const currentList = mixtapes[currentMixtapeKey] || [];
            document.getElementById('mixtapeCountDisplay').textContent = `(${currentList.length} morceaux)`;

            const container = document.getElementById('mixtapeList');
            container.innerHTML = currentList.map((track, idx) => `
                <div class="playlist-card" style="display: flex; align-items: center; gap: 8px;">
                    <div style="display: flex; flex-direction: column; gap: 2px;">
                        <button class="btn-secondary" style="padding: 2px 5px; font-size: 10px;" onclick="deplacerMorceau(${idx}, -1)" ${idx === 0 ? 'disabled style="opacity:0.3;"' : ''}>▲</button>
                        <button class="btn-secondary" style="padding: 2px 5px; font-size: 10px;" onclick="deplacerMorceau(${idx}, 1)" ${idx === currentList.length - 1 ? 'disabled style="opacity:0.3;"' : ''}>▼</button>
                    </div>
                    <img class="playlist-thumb" src="${track.pochette || 'pochettes/placeholder.png'}" alt="Cover">
                    <div class="playlist-info">
                        <div class="playlist-artist">${idx + 1}. ${track.artist}</div>
                        <div class="playlist-title">Face ${track.face} : ${track.title}</div>
                        ${track.bpm ? `<span class="playlist-bpm">${track.bpm} BPM</span>` : ''}
                    </div>
                    <button class="btn-remove-track" onclick="retirerMorceau('${track.id}')" title="Retirer">✖</button>
                </div>
            `).join('');
        }

        function ouvrirVuePleinEcran() {
            const modal = document.getElementById('mixtapeFullscreenModal');
            document.getElementById('fsMixtapeTitle').textContent = currentMixtapeKey;
            const currentList = mixtapes[currentMixtapeKey] || [];
            
            const fsContainer = document.getElementById('fsMixtapeList');
            fsContainer.innerHTML = currentList.map((track, idx) => {
                const dureePropre = formatDurationJS(track.duration);
                return `
                    <div class="fs-track-card" style="display: flex; align-items: center; gap: 12px;">
                        <img class="fs-track-thumb" src="${track.pochette || 'pochettes/placeholder.png'}" alt="Cover">
                        <div style="flex-grow:1; overflow:hidden;">
                            <div style="font-size:14px; font-weight:bold; text-transform:uppercase;">${idx + 1}. ${track.artist} - ${track.title}</div>
                            <div style="font-size:12px; color:var(--text-muted); margin-top:3px;">
                                Face ${track.face} 
                                ${dureePropre ? '• ' + dureePropre : ''} 
                                ${track.bpm ? '• ' + track.bpm + ' BPM' : ''} 
                                ${track.year ? '• ' + track.year : ''}
                            </div>
                        </div>
                    </div>
                `;
            }).join('');
            
            modal.style.display = 'block';
        }

        function fermerVuePleinEcran() {
            document.getElementById('mixtapeFullscreenModal').style.display = 'none';
        }

        function exporterMixtapeActive() {
            const mixtapesExport = nettoyerMixtapes(mixtapes);
            const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(mixtapesExport, null, 2));
            const downloadAnchor = document.createElement('a');
            downloadAnchor.setAttribute("href", dataStr);
            downloadAnchor.setAttribute("download", "mixtapes.json");
            document.body.appendChild(downloadAnchor);
            downloadAnchor.click();
            downloadAnchor.remove();
            alert("Fichier 'mixtapes.json' généré ! Pense à le placer dans ton dossier principal sur le PC avant de lancer ton .bat.");
        }

        function importerMixtapeFichier(event) {
            const fileReader = new FileReader();
            fileReader.onload = function(e) {
                try {
                    const importedData = JSON.parse(e.target.result);
                    if (Array.isArray(importedData)) {
                        const nomPerso = prompt("Nom pour la mixtape importée :", "Imported Mixtape");
                        if (nomPerso) {
                            const fullKey = "Mixtape " + nomPerso;
                            mixtapes[fullKey] = importedData.map(track => ({
                                ...track,
                                duration: formatDurationJS(track.duration)
                            }));
                            currentMixtapeKey = fullKey;
                            sauvegarderMixtapes();
                            rafraichirSelecteur();
                            renderMixtapePanel();
                            alert("Mixtape importée avec succès !");
                        }
                    } else if (importedData && typeof importedData === "object") {
                        const nettoyees = nettoyerMixtapes(importedData);
                        mixtapes = { ...mixtapes, ...nettoyees };
                        currentMixtapeKey = Object.keys(nettoyees)[0] || currentMixtapeKey;
                        sauvegarderMixtapes();
                        rafraichirSelecteur();
                        renderMixtapePanel();
                        alert("Mixtapes importées avec succès !");
                    } else {
                        alert("Format de fichier non valide.");
                    }
                } catch(err) {
                    alert("Erreur lors de la lecture du fichier JSON.");
                }
            };
            fileReader.readAsText(event.target.files[0]);
        }

        function copierMixtapePressePapier() {
            const textToCopy = JSON.stringify(nettoyerMixtapes(mixtapes), null, 2);
            navigator.clipboard.writeText(textToCopy).then(() => {
                alert("Toutes vos mixtapes ont été copiées dans le presse-papier !");
            }).catch(err => {
                alert("Impossible de copier dans le presse-papier.");
            });
        }

        function renderGenreButtons() {
            const container = document.getElementById('genreButtonsContainer');
            container.innerHTML = "";

            const allBtn = document.createElement('button');
            allBtn.className = `nav-btn ${selectedGenres.size === 0 ? 'active' : ''}`;
            allBtn.textContent = "Tous";
            allBtn.onclick = () => {
                selectedGenres.clear();
                renderGenreButtons();
                renderCollectionGrid();
            };
            container.appendChild(allBtn);

            genresAuto.forEach(g => {
                const isActive = selectedGenres.has(g.toUpperCase());
                const btn = document.createElement('button');
                btn.className = `nav-btn ${isActive ? 'active' : ''}`;
                btn.textContent = g.toLowerCase();
                btn.onclick = () => {
                    if (selectedGenres.has(g.toUpperCase())) {
                        selectedGenres.delete(g.toUpperCase());
                    } else {
                        selectedGenres.add(g.toUpperCase());
                    }
                    renderGenreButtons();
                    renderCollectionGrid();
                };
                container.appendChild(btn);
            });
        }

        function renderCollectionGrid() {
            const textSearch = document.getElementById('filterText').value.toLowerCase().trim();
            const yearSearch = document.getElementById('filterYear').value.trim();
            const bpmMin = parseInt(document.getElementById('filterBpmMin').value) || 0;
            const bpmMax = parseInt(document.getElementById('filterBpmMax').value) || 999;

            const filtered = vinylData.filter(item => {
                const matchText = !textSearch || 
                    item.artist.toLowerCase().includes(textSearch) || 
                    item.titleA.toLowerCase().includes(textSearch) || 
                    item.titleB.toLowerCase().includes(textSearch);

                const itemGenre = item.genre ? item.genre.toUpperCase() : "N/C";
                const matchGenre = (selectedGenres.size === 0) || selectedGenres.has(itemGenre);
                
                const matchYear = !yearSearch || (item.year && item.year.toString().includes(yearSearch));

                const bpA = parseInt(item.bpmA) || 0;
                const bpB = parseInt(item.bpmB) || 0;
                const matchBpm = (bpA >= bpmMin && bpA <= bpmMax) || (bpB >= bpmMin && bpB <= bpmMax) || (bpmMin === 0 && bpmMax === 999);

                return matchText && matchGenre && matchYear && matchBpm;
            });

            document.getElementById('recordCount').textContent = filtered.length;

            const grid = document.getElementById('vinylGrid');
            grid.innerHTML = filtered.map((item, index) => {
                const imgTag = (item.pochette && item.pochette !== "pochettes/placeholder.png")
                    ? `<img class="cover-image" src="${item.pochette}" alt="Cover">`
                    : `<div style="color:#777; font-size:10px; text-align:center; padding:10px;">💿 NO COVER</div>`;

                return `
                    <div class="vinyl-card">
                        <div class="cover-wrapper">${imgTag}</div>
                        <div class="vinyl-details">
                            <div>
                                <div class="vinyl-artist">${item.artist}</div>
                                <div class="meta-info">${item.year || ''} ${item.genre ? '• ' + item.genre : ''}</div>

                                <div class="track-item">
                                    <div>
                                        <strong>A:</strong> ${item.titleA || 'N/C'} 
                                        ${item.bpmA ? `<span style="color:#0369a1; font-weight:bold;">(${item.bpmA} BPM)</span>` : ''}
                                    </div>
                                    <button class="btn-add-track" onclick="ajouterMorceau('${item.id}', 'A')">+ Mixtape</button>
                                </div>

                                ${item.titleB ? `
                                <div class="track-item">
                                    <div>
                                        <strong>B:</strong> ${item.titleB} 
                                        ${item.bpmB ? `<span style="color:#0369a1; font-weight:bold;">(${item.bpmB} BPM)</span>` : ''}
                                    </div>
                                    <button class="btn-add-track" onclick="ajouterMorceau('${item.id}', 'B')">+ Mixtape</button>
                                </div>
                                ` : ''}
                            </div>
                        </div>
                    </div>
                `;
            }).join('');
        }

        ['filterText', 'filterYear', 'filterBpmMin', 'filterBpmMax'].forEach(id => {
            document.getElementById(id).addEventListener('input', renderCollectionGrid);
        });

        rafraichirSelecteur();
        renderMixtapePanel();
        renderGenreButtons();
        renderCollectionGrid();

        window.addEventListener('DOMContentLoaded', () => {
            fetch('mixtapes.json?v=' + new Date().getTime(), { cache: 'no-store' })
                .then(response => {
                    if (!response.ok) throw new Error("Fichier mixtapes.json introuvable");
                    return response.json();
                })
                .then(data => {
                    if (data && Object.keys(data).length > 0) {
                        const nettoyees = nettoyerMixtapes(data);
                        const newDataStr = JSON.stringify(nettoyees);
                        const oldDataStr = localStorage.getItem('user_mixtapes');
                        
                        if (oldDataStr !== newDataStr) {
                            mixtapes = nettoyees;
                            localStorage.setItem('user_mixtapes', newDataStr);
                            location.reload();
                        }
                    }
                })
                .catch(err => {
                    console.log("Utilisation du cache local :", err);
                });
        });
    </script>
</body>
</html>
"""

try:
    with open("Mixtape.html", "w", encoding="utf-8") as f:
        f.write(html_mixtape)
    print("✅ Page web Mixtape générée avec succès : Mixtape.html")
except Exception as e:
    print(f"❌ Erreur lors de la création de Mixtape.html : {e}")


# =====================================================================
# GENERATION DE LA PAGE VENTE.HTML
# =====================================================================
html_vente = f"""<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <title>Disques à Vendre</title>
    <style>
        :root {{ --discogs-black: #111111; --discogs-yellow: #f5c518; --purple-main: #8b5cf6; --light-bg: #f8f9fa; --border-color: #e5e7eb; --text-muted: #6b7280; }}
        * {{ box-sizing: border-box; margin: 0; padding: 0; font-family: sans-serif; }}
        body {{ background-color: var(--light-bg); color: var(--discogs-black); padding-bottom: 50px; }}
        header {{ background-color: var(--discogs-black); color: white; padding: 20px; border-bottom: 4px solid #e11d48; position: relative; display: flex; align-items: center; justify-content: center; }}
        header h1 {{ font-size: 24px; color: #ffffff; }}
        .global-counter {{ position: absolute; left: 20px; background: rgba(255, 255, 255, 0.1); border: 1px solid rgba(255, 255, 255, 0.2); padding: 6px 14px; border-radius: 6px; font-size: 14px; font-weight: bold; color: #ffffff; }}
        .global-counter span {{ color: #f43f5e; font-size: 16px; margin-left: 5px; }}
        
        .sticky-wrapper {{ position: -webkit-sticky; position: sticky; top: 0; z-index: 100; background-color: var(--light-bg); padding-top: 15px; padding-bottom: 10px; border-bottom: 1px solid var(--border-color); box-shadow: 0 4px 6px -1px rgba(0,0,0,0.05); }}
        .container {{ max-width: 1350px; margin: 0 auto; padding: 0 15px; }}
        
        .search-container {{ background: white; padding: 20px; border-radius: 8px; border: 1px solid var(--border-color); box-shadow: 0 2px 4px rgba(0,0,0,0.02); }}
        .search-row-wrapper {{ display: flex; gap: 15px; align-items: center; width: 100%; }}
        
        .search-box-container {{ position: relative; flex-grow: 1; }}
        .search-box {{ width: 100%; padding: 12px 40px 12px 12px; font-size: 16px; border: 2px solid var(--border-color); border-radius: 6px; outline: none; }}
        
        .clear-search-btn {{ position: absolute; right: 12px; top: 50%; transform: translateY(-50%); background: none; border: none; font-size: 16px; color: #aaa; cursor: pointer; display: none; }}
        .clear-search-btn:hover {{ color: #555; }}
        
        .back-btn {{ background-color: var(--discogs-black); color: white; border: 2px solid var(--discogs-black); padding: 11px 24px; font-size: 15px; font-weight: bold; border-radius: 6px; cursor: pointer; text-decoration: none; text-align: center; white-space: nowrap; transition: all 0.2s ease; }}
        .back-btn:hover {{ background-color: var(--discogs-yellow); color: var(--discogs-black); }}
        .mixtape-btn {{ background-color: var(--purple-main); color: white; border: 2px solid var(--purple-main); padding: 11px 20px; font-size: 15px; font-weight: bold; border-radius: 6px; cursor: pointer; text-decoration: none; text-align: center; white-space: nowrap; transition: all 0.2s ease; }}
        .mixtape-btn:hover {{ background-color: #7c3aed; border-color: #7c3aed; }}
        
        .navigation-filters {{ display: flex; flex-direction: column; gap: 12px; padding-top: 10px; border-top: 1px dashed var(--border-color); margin-top: 15px; }}
        .filter-row {{ display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }}
        .filter-label {{ font-size: 13px; font-weight: bold; color: var(--text-muted); text-transform: uppercase; min-width: 90px; }}
        .nav-btn {{ background: white; border: 1px solid var(--border-color); padding: 6px 12px; font-size: 14px; font-weight: 600; border-radius: 4px; cursor: pointer; text-transform: capitalize; }}
        .nav-btn.active {{ background: #e11d48; color: white; border-color: #e11d48; }}

        .vinyl-grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(190px, 1fr)); gap: 15px; margin-top: 20px; }}
        .vinyl-card {{ background: white; border: 1px solid var(--border-color); border-radius: 6px; overflow: hidden; display: flex; flex-direction: column; box-shadow: 0 3px 5px rgba(0,0,0,0.02); position: relative; }}
        
        .badge-qte {{ position: absolute; top: 8px; left: 8px; background: linear-gradient(135deg, #ffe01b, #f59e0b); color: #111111; font-size: 12px; font-weight: 800; padding: 2px 8px; border-radius: 12px; border: 2px solid #ffffff; box-shadow: 0 4px 8px rgba(0,0,0,0.3); z-index: 10; }}
        .badge-prix {{ position: absolute; top: 8px; right: 8px; background: #e11d48; color: #ffffff; font-size: 11px; font-weight: 800; padding: 4px 8px; border-radius: 12px; border: 2px solid #ffffff; box-shadow: 0 4px 8px rgba(0,0,0,0.3); z-index: 10; }}

        .cover-wrapper {{ aspect-ratio: 1; background: #222; display: flex; align-items: center; justify-content: center; position: relative; border-bottom: 1px solid var(--border-color); overflow: hidden; }}
        .cover-image {{ width: 100%; height: 100%; object-fit: cover; }}
        .cover-placeholder {{ color: #777; font-size: 11px; font-weight: bold; padding: 10px; text-align: center; text-transform: uppercase; }}
        .vinyl-details {{ padding: 10px; flex-grow: 1; display: flex; flex-direction: column; justify-content: space-between; }}
        .tag-type {{ align-self: flex-start; font-size: 9px; font-weight: 700; text-transform: uppercase; padding: 1px 4px; border-radius: 2px; background: #e2d9f3; color: #432874; margin-bottom: 6px; }}
        .vinyl-artist {{ font-size: 13px; font-weight: 700; text-transform: uppercase; line-height: 1.2; margin-bottom: 4px; }}
        .meta-info {{ font-size: 11px; color: var(--text-muted); margin-bottom: 3px; line-height: 1.3; }}
        .tracks-block {{ border-top: 1px solid var(--border-color); margin-top: 6px; padding-top: 6px; }}
        .track-a {{ font-size: 11px; color: #111111; margin-bottom: 3px; line-height: 1.2; }}
        .track-b {{ font-size: 11px; color: #111111; line-height: 1.2; }}
        .discogs-link {{ display: inline-block; margin-top: 10px; width: 100%; text-align: center; background-color: var(--discogs-black); color: white; text-decoration: none; padding: 6px; font-size: 11px; font-weight: 600; border-radius: 4px; }}
        .discogs-link:hover {{ background-color: #e11d48; color: white; }}
        
        .scroll-to-top {{ position: fixed; bottom: 25px; right: 25px; background-color: var(--discogs-black); color: white; border: 2px solid #e11d48; width: 45px; height: 45px; border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 20px; cursor: pointer; box-shadow: 0 4px 10px rgba(0,0,0,0.3); z-index: 1000; opacity: 0; visibility: hidden; transition: all 0.3s ease; }}
        .scroll-to-top.visible {{ opacity: 1; visibility: visible; }}
        .scroll-to-top:hover {{ background-color: #e11d48; color: white; transform: scale(1.1); }}

        @media print {{
            @page {{ size: A4 portrait; margin: 12mm 7mm 7mm 7mm; }}
            body {{ background: white !important; padding-bottom: 0 !important; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
            header, .sticky-wrapper, .scroll-to-top, .discogs-link, .global-counter {{ display: none !important; }}
            .container {{ max-width: 100% !important; padding: 0 !important; margin-top: 0 !important; }}
            .container > div:first-child {{ display: none !important; }}
            .vinyl-grid {{ grid-template-columns: repeat(5, 1fr) !important; gap: 5px !important; margin-top: 2mm !important; }}
            .vinyl-card {{ break-inside: avoid; page-break-inside: avoid; border: 1px solid #ccc !important; box-shadow: none !important; height: 64.5mm; overflow: hidden; }}
            .cover-wrapper {{ aspect-ratio: auto !important; height: 32mm !important; }}
            .vinyl-details {{ padding: 4px !important; }}
            .tag-type {{ font-size: 6.5px !important; margin-bottom: 1px !important; padding: 0 3px !important; }}
            .vinyl-artist {{ font-size: 8.5px !important; margin-bottom: 1px !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
            .meta-info {{ font-size: 7px !important; margin-bottom: 1px !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
            .tracks-block {{ margin-top: 2px !important; padding-top: 2px !important; }}
            .track-a, .track-b {{ font-size: 7.5px !important; line-height: 1.1 !important; margin-bottom: 1px !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
            .badge-qte {{ font-size: 8px !important; padding: 1px 4px !important; top: 3px !important; left: 3px !important; }}
            .badge-prix {{ font-size: 8px !important; padding: 1px 4px !important; top: 3px !important; right: 3px !important; }}
        }}
        
        @media (max-width: 768px) {{ header {{ flex-direction: column; gap: 10px; text-align: center; }} .global-counter {{ position: static; margin-bottom: 5px; }} .search-row-wrapper {{ flex-direction: column; gap: 10px; }} .back-btn, .mixtape-btn {{ width: 100%; }} }}
    </style>
</head>
<body>
    <header>
        <div class="global-counter">Total à vendre : <span id="totalVenteCounter">0</span></div>
        <h1>🏷️ Disques à Vendre</h1>
    </header>
    <div class="sticky-wrapper">
        <div class="container">
            <div class="search-container">
                <div class="search-row-wrapper">
                    <a href="index.html" class="back-btn">⬅ Retour à la collection</a>
                    <a href="Mixtape.html" class="mixtape-btn">🎧 Mixtapes ➔</a>
                    <div class="search-box-container">
                        <input type="text" id="searchBox" class="search-box" placeholder="Rechercher un disque à vendre...">
                        <button id="clearSearch" class="clear-search-btn" title="Effacer la recherche">✖</button>
                    </div>
                </div>
                <div class="navigation-filters">
                    <div class="filter-row" id="typeButtonsContainer">
                        <span class="filter-label">Type :</span>
                        <button class="nav-btn type-filter active" data-type="ALL">Tous</button>
                    </div>
                </div>
            </div>
        </div>
    </div>
    <div class="container" style="margin-top: 20px;">
        <div style="margin-bottom:15px; font-size:14px; color:var(--text-muted);">Disques affichés : <span id="recordCount">0</span></div>
        <div class="vinyl-grid" id="vinylGrid"></div>
    </div>
    <button class="scroll-to-top" id="scrollTopBtn" title="Retour en haut">▲</button>

    <script>
        const fullData = {json_data};
        const venteData = fullData.filter(item => item.a_vendre === true && item.qte_vente > 0);
        const typesAuto = {json_types};

        let currentType = "ALL";
        let currentSearch = "";

        document.getElementById('totalVenteCounter').textContent = venteData.length;

        const typeButtonsContainer = document.getElementById('typeButtonsContainer');
        typesAuto.forEach(t => {{
            const btn = document.createElement('button');
            btn.className = 'nav-btn type-filter';
            btn.dataset.type = t;
            btn.textContent = t.toLowerCase();
            typeButtonsContainer.appendChild(btn);
        }});

        function renderGrid() {{
            let filtered = venteData.filter(item => {{
                const matchesType = (currentType === "ALL" || item.type === currentType);
                const matchesSearch = !currentSearch || 
                    (item.artist && item.artist.toLowerCase().includes(currentSearch)) ||
                    (item.titleA && item.titleA.toLowerCase().includes(currentSearch)) ||
                    (item.titleB && item.titleB.toLowerCase().includes(currentSearch)) ||
                    (item.country && item.country.toLowerCase().includes(currentSearch)) ||
                    (item.label && item.label.toLowerCase().includes(currentSearch));
                return matchesType && matchesSearch;
            }});

            document.getElementById('recordCount').textContent = filtered.length;
            
            const grid = document.getElementById('vinylGrid');
            grid.innerHTML = filtered.map(item => {{
                const badgePrix = item.prix ? `<div class="badge-prix">${{item.prix}}</div>` : '';
                const badgeQte = `<div class="badge-qte">x${{item.qte_vente || 1}}</div>`;
                
                const imgTag = (item.pochette && item.pochette !== "pochettes/placeholder.png")
                    ? `<img class="cover-image" src="${{item.pochette}}" alt="Pochette" loading="lazy">`
                    : `<div class="cover-placeholder">💿 ${{item.genre || 'VINYL'}}</div>`;

                const linkTag = (item.url && item.url !== '#')
                    ? `<a href="${{item.url}}" target="_blank" class="discogs-link">VOIR SUR DISCOGS</a>`
                    : '';

                return `
                    <div class="vinyl-card">
                        ${{badgeQte}}
                        ${{badgePrix}}
                        <div class="cover-wrapper">${{imgTag}}</div>
                        <div class="vinyl-details">
                            <div>
                                <div class="tag-type">${{item.type || 'SINGLE'}}</div>
                                <div class="vinyl-artist">${{item.artist || 'ARTISTE INCONNU'}}</div>
                                <div class="meta-info">${{item.year ? item.year : ''}}${{item.country ? ' • ' + item.country : ''}}</div>
                                <div class="meta-info" style="font-style:italic; color:#4b5563;">${{item.label || ''}}</div>
                                
                                <div class="tracks-block">
                                    <div class="track-a"><strong>A:</strong> ${{item.titleA || 'N/C'}} ${{item.durationA ? '['+item.durationA+']' : ''}}</div>
                                    ${{item.titleB ? `<div class="track-b"><strong>B:</strong> ${{item.titleB}} ${{item.durationB ? '['+item.durationB+']' : ''}}</div>` : ''}}
                                </div>
                            </div>
                            ${{linkTag}}
                        </div>
                    </div>
                `;
            }}).join('');
        }}

        document.getElementById('searchBox').addEventListener('input', (e) => {{
            currentSearch = e.target.value.toLowerCase().trim();
            document.getElementById('clearSearch').style.display = currentSearch ? 'block' : 'none';
            renderGrid();
        }});

        document.getElementById('clearSearch').addEventListener('click', () => {{
            const sb = document.getElementById('searchBox');
            sb.value = "";
            currentSearch = "";
            document.getElementById('clearSearch').style.display = 'none';
            sb.focus();
            renderGrid();
        }});

        document.addEventListener('click', (e) => {{
            if (e.target.classList.contains('type-filter')) {{
                document.querySelectorAll('.type-filter').forEach(b => b.classList.remove('active'));
                e.target.classList.add('active');
                currentType = e.target.dataset.type;
                renderGrid();
            }}
        }});

        const scrollTopBtn = document.getElementById('scrollTopBtn');
        window.addEventListener('scroll', () => {{
            if (window.scrollY > 300) {{
                scrollTopBtn.classList.add('visible');
            }} else {{
                scrollTopBtn.classList.remove('visible');
            }}
        }});

        scrollTopBtn.addEventListener('click', () => {{
            window.scrollTo({{ top: 0, behavior: 'smooth' }});
        }});

        renderGrid();

        if (new URLSearchParams(window.location.search).get('print') === '1') {{
            document.querySelectorAll('img[loading="lazy"]').forEach(img => img.removeAttribute('loading'));
            window.addEventListener('load', () => setTimeout(() => window.print(), 500));
        }}
    </script>
</body>
</html>
"""

try:
    with open("Vente.html", "w", encoding="utf-8") as f:
        f.write(html_vente)
    print("✅ Page web Vente générée avec succès : Vente.html")
except Exception as e:
    print(f"❌ Erreur lors de la création de Vente.html : {e}")


# =====================================================================
# GENERATION DE LA PAGE WANTED.HTML
# =====================================================================
html_wanted = f"""<!DOCTYPE html>
<html lang="fr">
<head>
    <meta charset="UTF-8">
    <title>Liste Wanted - Recherche de Vinyles</title>
    <style>
        :root {{ --discogs-black: #111111; --discogs-yellow: #f5c518; --purple-main: #8b5cf6; --light-bg: #f8f9fa; --border-color: #e5e7eb; --text-muted: #6b7280; }}
        * {{ box-sizing: border-box; margin: 0; padding: 0; font-family: sans-serif; }}
        body {{ background-color: var(--light-bg); color: var(--discogs-black); padding-bottom: 50px; }}
        header {{ background-color: var(--discogs-black); color: white; padding: 20px; border-bottom: 4px solid var(--discogs-yellow); position: relative; display: flex; align-items: center; justify-content: center; }}
        header h1 {{ font-size: 24px; color: var(--discogs-yellow); }}
        .sticky-wrapper {{ position: -webkit-sticky; position: sticky; top: 0; z-index: 100; background-color: var(--light-bg); padding-top: 15px; padding-bottom: 10px; border-bottom: 1px solid var(--border-color); box-shadow: 0 4px 6px -1px rgba(0,0,0,0.05); }}
        .container {{ max-width: 1350px; margin: 0 auto; padding: 0 15px; }}
        
        .search-container {{ background: white; padding: 20px; border-radius: 8px; border: 1px solid var(--border-color); box-shadow: 0 2px 4px rgba(0,0,0,0.02); }}
        .search-row-wrapper {{ display: flex; gap: 15px; align-items: center; width: 100%; }}
        
        .search-box-container {{ position: relative; flex-grow: 1; }}
        .search-box {{ width: 100%; padding: 12px 40px 12px 12px; font-size: 16px; border: 2px solid var(--border-color); border-radius: 6px; outline: none; }}
        
        .clear-search-btn {{ position: absolute; right: 12px; top: 50%; transform: translateY(-50%); background: none; border: none; font-size: 16px; color: #aaa; cursor: pointer; display: none; }}
        .clear-search-btn:hover {{ color: #555; }}
        
        .back-btn {{ background-color: var(--discogs-black); color: white; border: 2px solid var(--discogs-black); padding: 11px 24px; font-size: 15px; font-weight: bold; border-radius: 6px; cursor: pointer; text-decoration: none; text-align: center; white-space: nowrap; transition: all 0.2s ease; }}
        .back-btn:hover {{ background-color: var(--discogs-yellow); color: var(--discogs-black); }}
        .mixtape-btn {{ background-color: var(--purple-main); color: white; border: 2px solid var(--purple-main); padding: 11px 20px; font-size: 15px; font-weight: bold; border-radius: 6px; cursor: pointer; text-decoration: none; text-align: center; white-space: nowrap; transition: all 0.2s ease; }}
        .mixtape-btn:hover {{ background-color: #7c3aed; border-color: #7c3aed; }}
        
        .wanted-grid {{ display: grid; grid-template-columns: repeat(auto-fill, minmax(200px, 1fr)); gap: 15px; margin-top: 20px; }}
        .wanted-card {{ background: white; border: 1px solid var(--border-color); border-radius: 6px; overflow: hidden; display: flex; flex-direction: column; box-shadow: 0 3px 5px rgba(0,0,0,0.02); }}
        .cover-wrapper {{ aspect-ratio: 1; background: #222; display: flex; align-items: center; justify-content: center; overflow: hidden; border-bottom: 1px solid var(--border-color); }}
        .cover-image {{ width: 100%; height: 100%; object-fit: cover; }}
        .card-details {{ padding: 12px; flex-grow: 1; display: flex; flex-direction: column; justify-content: space-between; }}
        .artist-name {{ font-size: 14px; font-weight: bold; text-transform: uppercase; margin-bottom: 4px; }}
        .track-title {{ font-size: 12px; color: #374151; margin-bottom: 8px; }}
        .comment-box {{ font-size: 11px; font-style: italic; color: var(--text-muted); margin-bottom: 10px; background: #f3f4f6; padding: 6px; border-radius: 4px; }}
        .discogs-link {{ display: block; width: 100%; text-align: center; background-color: var(--discogs-black); color: white; text-decoration: none; padding: 6px; font-size: 11px; font-weight: 600; border-radius: 4px; }}
        .discogs-link:hover {{ background-color: var(--discogs-yellow); color: var(--discogs-black); }}

        @media print {{
            @page {{ size: A4 portrait; margin: 12mm 7mm 7mm 7mm; }}
            body {{ background: white !important; padding-bottom: 0 !important; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
            header, .sticky-wrapper, .discogs-link {{ display: none !important; }}
            .container {{ max-width: 100% !important; padding: 0 !important; margin-top: 0 !important; }}
            .container > div:first-child {{ display: none !important; }}
            .wanted-grid {{ grid-template-columns: repeat(5, 1fr) !important; gap: 5px !important; margin-top: 2mm !important; }}
            .wanted-card {{ break-inside: avoid; page-break-inside: avoid; border: 1px solid #ccc !important; box-shadow: none !important; height: 64.5mm; overflow: hidden; }}
            .cover-wrapper {{ aspect-ratio: auto !important; height: 34mm !important; }}
            .card-details {{ padding: 5px !important; }}
            .artist-name {{ font-size: 9px !important; margin-bottom: 2px !important; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
            .track-title {{ font-size: 8px !important; margin-bottom: 3px !important; display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; }}
            .comment-box {{ font-size: 7.5px !important; padding: 2px 4px !important; margin-bottom: 0 !important; display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; }}
        }}
        
        @media (max-width: 768px) {{ .search-row-wrapper {{ flex-direction: column; gap: 10px; }} .back-btn, .mixtape-btn {{ width: 100%; }} }}
    </style>
</head>
<body>
    <header>
        <h1>🎯 Liste Wanted / Achats souhaités</h1>
    </header>
    <div class="sticky-wrapper">
        <div class="container">
            <div class="search-container">
                <div class="search-row-wrapper">
                    <a href="index.html" class="back-btn">⬅ Retour à la collection</a>
                    <a href="Mixtape.html" class="mixtape-btn">🎧 Mixtapes ➔</a>
                    <div class="search-box-container">
                        <input type="text" id="searchBox" class="search-box" placeholder="Rechercher dans la liste wanted...">
                        <button id="clearSearch" class="clear-search-btn" title="Effacer la recherche">✖</button>
                    </div>
                </div>
            </div>
        </div>
    </div>
    <div class="container" style="margin-top: 20px;">
        <div style="margin-bottom:15px; font-size:14px; color:var(--text-muted);">Recherchés affichés : <span id="wantedCount">0</span></div>
        <div class="wanted-grid" id="wantedGrid"></div>
    </div>
    <script>
        const wantedData = {json_wanted_data};
        let currentSearch = "";

        function renderWantedGrid() {{
            const filtered = wantedData.filter(item => {{
                if (!currentSearch) return true;
                return (item.artist && item.artist.toLowerCase().includes(currentSearch)) ||
                       (item.title && item.title.toLowerCase().includes(currentSearch)) ||
                       (item.comment && item.comment.toLowerCase().includes(currentSearch));
            }});

            document.getElementById('wantedCount').textContent = filtered.length;
            
            const grid = document.getElementById('wantedGrid');
            grid.innerHTML = filtered.map(item => {{
                const imgTag = (item.pochette && item.pochette !== "pochettes/placeholder.png")
                    ? `<img class="cover-image" src="${{item.pochette}}" alt="Pochette" loading="lazy">`
                    : `<div style="color:#777; font-size:11px; font-weight:bold;">🔍 WANTED</div>`;
                    
                const linkTag = (item.url && item.url !== '#')
                    ? `<a href="${{item.url}}" target="_blank" class="discogs-link">VOIR SUR DISCOGS</a>`
                    : '';
                    
                return `
                    <div class="wanted-card">
                        <div class="cover-wrapper">${{imgTag}}</div>
                        <div class="card-details">
                            <div>
                                <div class="artist-name">${{item.artist || 'ARTISTE INCONNU'}}</div>
                                <div class="track-title">${{item.title || ''}}</div>
                                ${{item.comment ? `<div class="comment-box">${{item.comment}}</div>` : ''}}
                            </div>
                            ${{linkTag}}
                        </div>
                    </div>
                `;
            }}).join('');
        }}

        document.getElementById('searchBox').addEventListener('input', (e) => {{
            currentSearch = e.target.value.toLowerCase().trim();
            document.getElementById('clearSearch').style.display = currentSearch ? 'block' : 'none';
            renderWantedGrid();
        }});

        document.getElementById('clearSearch').addEventListener('click', () => {{
            const sb = document.getElementById('searchBox');
            sb.value = "";
            currentSearch = "";
            document.getElementById('clearSearch').style.display = 'none';
            sb.focus();
            renderWantedGrid();
        }});

        renderWantedGrid();

        if (new URLSearchParams(window.location.search).get('print') === '1') {{
            document.querySelectorAll('img[loading="lazy"]').forEach(img => img.removeAttribute('loading'));
            window.addEventListener('load', () => setTimeout(() => window.print(), 500));
        }}
    </script>
</body>
</html>
"""

try:
    with open("Wanted.html", "w", encoding="utf-8") as f:
        f.write(html_wanted)
    print("✅ Page web Wanted générée avec succès : Wanted.html")
except Exception as e:
    print(f"❌ Erreur lors de la création de Wanted.html : {e}")