#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script d'automatisation pour remplir le template Evolution_missionnement.xlsx
avec les données des fichiers CA_Construction.csv et Missions_Construction.csv
"""

import pandas as pd
import openpyxl
from openpyxl import load_workbook
import warnings
import sys
from datetime import datetime
import os

# Supprimer les avertissements
warnings.filterwarnings('ignore')

def clean_numeric_value(value, keep_decimals=False):
    """Nettoie et convertit les valeurs numériques"""
    if pd.isna(value) or value is None or value == '':
        return None
    
    # Si c'est déjà un nombre
    if isinstance(value, (int, float)):
        if keep_decimals:
            return float(value)
        else:
            return int(round(float(value)))
    
    # Si c'est une chaîne
    if isinstance(value, str):
        # Remplacer la virgule par un point pour les décimales
        value = str(value).replace(',', '.')
        # Supprimer les espaces
        value = value.replace(' ', '')
        # Supprimer le symbole %
        value = value.replace('%', '')
        
        try:
            num = float(value)
            if keep_decimals:
                return num
            else:
                return int(round(num))
        except:
            return None
    
    return None

def main():
    print("=" * 60)
    print("SCRIPT D'AUTOMATISATION - EVOLUTION MISSIONNEMENT")
    print("=" * 60)
    print(f"Date d'exécution : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
    
    try:
        # 1. Charger les fichiers CSV avec détection automatique du séparateur
        print("📂 Chargement des fichiers CSV...")
        
        # Charger CA_Construction.csv avec détection du séparateur
        ca_df = None
        try:
            # Essayer différents séparateurs
            for sep in [';', ',', '\t', '|']:
                try:
                    temp_df = pd.read_csv('CA_Construction.csv', encoding='utf-8', sep=sep, nrows=5)
                    if len(temp_df.columns) > 1:  # Si on a plus d'une colonne, c'est probablement le bon séparateur
                        ca_df = pd.read_csv('CA_Construction.csv', encoding='utf-8', sep=sep)
                        print(f"   ✓ CA_Construction.csv chargé avec séparateur '{sep}' : {len(ca_df)} lignes")
                        print(f"     Colonnes : {list(ca_df.columns)}")
                        break
                except:
                    continue
            
            if ca_df is None:
                # Si aucun séparateur ne fonctionne, utiliser la détection automatique
                ca_df = pd.read_csv('CA_Construction.csv', encoding='utf-8')
                print(f"   ✓ CA_Construction.csv chargé (auto-détection) : {len(ca_df)} lignes")
                print(f"     Colonnes : {list(ca_df.columns)}")
        except Exception as e:
            print(f"   ❌ Erreur lors du chargement de CA_Construction.csv : {e}")
            raise
        
        # Charger Missions_Construction.csv avec détection du séparateur
        missions_df = None
        try:
            for sep in [';', ',', '\t', '|']:
                try:
                    temp_df = pd.read_csv('Missions_Construction.csv', encoding='utf-8', sep=sep, nrows=5)
                    if len(temp_df.columns) > 1:
                        missions_df = pd.read_csv('Missions_Construction.csv', encoding='utf-8', sep=sep)
                        print(f"   ✓ Missions_Construction.csv chargé avec séparateur '{sep}' : {len(missions_df)} lignes")
                        print(f"     Colonnes : {list(missions_df.columns)}")
                        break
                except:
                    continue
            
            if missions_df is None:
                missions_df = pd.read_csv('Missions_Construction.csv', encoding='utf-8')
                print(f"   ✓ Missions_Construction.csv chargé (auto-détection) : {len(missions_df)} lignes")
                print(f"     Colonnes : {list(missions_df.columns)}")
        except Exception as e:
            print(f"   ❌ Erreur lors du chargement de Missions_Construction.csv : {e}")
            raise
        
        # 2. Charger le template Excel
        print("\n📊 Chargement du template Excel...")
        
        # Vérifier que le fichier existe
        if not os.path.exists('Evolution_missionnement.xlsx'):
            print("❌ Erreur : Le fichier Evolution_missionnement.xlsx n'existe pas")
            return
        
        # Charger le workbook en préservant tous les éléments
        wb = load_workbook('Evolution_missionnement.xlsx', keep_vba=False, data_only=False, keep_links=True)
        
        if 'Construction' not in wb.sheetnames:
            print("❌ Erreur : La feuille 'Construction' n'existe pas dans le template")
            print(f"   Feuilles disponibles : {wb.sheetnames}")
            return
        
        ws = wb['Construction']
        print("   ✓ Feuille 'Construction' trouvée")
        
        # 3. Préparer les données
        print("\n🔄 Préparation des données...")
        
        # Créer un dictionnaire pour mapper les clients avec leurs données
        data_dict = {}
        
        # Identifier la colonne client dans CA_Construction
        ca_client_col = None
        for col in ca_df.columns:
            if 'client' in col.lower().strip():
                ca_client_col = col
                break
        
        if not ca_client_col and len(ca_df.columns) > 0:
            ca_client_col = ca_df.columns[0]
            print(f"   ⚠️ Colonne 'Clients' non trouvée, utilisation de '{ca_client_col}'")
        
        # Identifier la colonne client dans Missions_Construction
        missions_client_col = None
        for col in missions_df.columns:
            if 'client' in col.lower().strip():
                missions_client_col = col
                break
        
        if not missions_client_col:
            # Chercher dans les premières colonnes
            for i, col in enumerate(missions_df.columns[:3]):
                if missions_df[col].dtype == 'object':  # Colonne texte
                    missions_client_col = col
                    break
        
        print(f"   Colonne clients CA : '{ca_client_col}'")
        print(f"   Colonne clients Missions : '{missions_client_col}'")
        
        # Traiter les données de CA_Construction
        print("\n   Traitement des données CA...")
        ca_count = 0
        for _, row in ca_df.iterrows():
            if ca_client_col and ca_client_col in row:
                client = str(row[ca_client_col]).strip()
                if client and client != 'nan':
                    if client not in data_dict:
                        data_dict[client] = {}
                    
                    # Mapping flexible des colonnes CA
                    for col in ca_df.columns:
                        col_lower = col.lower().strip()
                        value = row[col]
                        
                        # CA 2024 en euros
                        if ('ca' in col_lower and '2024' in col_lower and '%' not in col):
                            data_dict[client]['ca_2024_euros'] = clean_numeric_value(value)
                        # CA 2024 en %
                        elif ('ca' in col_lower and '2024' in col_lower and '%' in col):
                            data_dict[client]['ca_2024_pct'] = clean_numeric_value(value, keep_decimals=True)
                        # CA 2025 en euros
                        elif ('ca' in col_lower and '2025' in col_lower and '%' not in col and 'prév' not in col_lower):
                            data_dict[client]['ca_2025_euros'] = clean_numeric_value(value)
                        # CA 2025 en %
                        elif ('ca' in col_lower and '2025' in col_lower and '%' in col):
                            data_dict[client]['ca_2025_pct'] = clean_numeric_value(value, keep_decimals=True)
                        # Delta CA
                        elif 'delta' in col_lower:
                            data_dict[client]['delta_ca'] = clean_numeric_value(value)
                        # Prévisionnel CA
                        elif ('prév' in col_lower or 'prevision' in col_lower) and 'ca' in col_lower:
                            data_dict[client]['previsionnel_ca'] = clean_numeric_value(value)
                    
                    ca_count += 1
        
        print(f"     ✓ {ca_count} clients traités depuis CA_Construction")
        
        # Traiter les données de Missions_Construction
        print("\n   Traitement des données Missions...")
        missions_count = 0
        for _, row in missions_df.iterrows():
            if missions_client_col and missions_client_col in row:
                client = str(row[missions_client_col]).strip()
                if client and client != 'nan':
                    if client not in data_dict:
                        data_dict[client] = {}
                    
                    # Mapping flexible des colonnes Missions
                    for col in missions_df.columns:
                        col_lower = col.lower().strip()
                        value = row[col]
                        
                        # Dossier/Missions 2024
                        if ('dossier' in col_lower or 'mission' in col_lower) and '2024' in col_lower:
                            data_dict[client]['missions_2024'] = clean_numeric_value(value)
                        # Dossier/Missions 2025
                        elif ('dossier' in col_lower or 'mission' in col_lower) and '2025' in col_lower:
                            data_dict[client]['missions_2025'] = clean_numeric_value(value)
                        # Delta Missions
                        elif 'delta' in col_lower and 'client' not in col_lower:
                            data_dict[client]['delta_missions'] = clean_numeric_value(value)
                        # Prévisionnel Missions
                        elif ('prév' in col_lower or 'previsionnel' in col_lower) and '2025' in col_lower:
                            data_dict[client]['previsionnel_missions'] = clean_numeric_value(value)
                    
                    missions_count += 1
        
        print(f"     ✓ {missions_count} clients traités depuis Missions_Construction")
        print(f"\n   ✓ Total : {len(data_dict)} clients uniques avec données")
        
        # 4. Remplir le template
        print("\n✏️ Remplissage du template Excel...")
        
        # Parcourir les lignes du template à partir de la ligne 4
        row_start = 4
        clients_updated = 0
        clients_not_found = []
        
        # Parcourir toutes les lignes
        for row_idx in range(row_start, ws.max_row + 1):
            # Lire le nom du client dans la colonne A
            client_cell = ws.cell(row=row_idx, column=1)
            client_name = client_cell.value
            
            if client_name and str(client_name).strip():
                client_name = str(client_name).strip()
                
                if client_name in data_dict:
                    client_data = data_dict[client_name]
                    
                    # Remplir les colonnes pour les missions
                    # Colonne B (2) : Missions 2024
                    if 'missions_2024' in client_data and client_data['missions_2024'] is not None:
                        ws.cell(row=row_idx, column=2).value = client_data['missions_2024']
                    
                    # Colonne C (3) : Missions 2025
                    if 'missions_2025' in client_data and client_data['missions_2025'] is not None:
                        ws.cell(row=row_idx, column=3).value = client_data['missions_2025']
                    
                    # Colonne D (4) : Delta Missions
                    if 'delta_missions' in client_data and client_data['delta_missions'] is not None:
                        ws.cell(row=row_idx, column=4).value = client_data['delta_missions']
                    
                    # Colonne E (5) : Prévisionnel Missions 2025
                    if 'previsionnel_missions' in client_data and client_data['previsionnel_missions'] is not None:
                        ws.cell(row=row_idx, column=5).value = client_data['previsionnel_missions']
                    
                    # Remplir les colonnes pour le CA
                    # Colonne F (6) : CA 2024 €
                    if 'ca_2024_euros' in client_data and client_data['ca_2024_euros'] is not None:
                        ws.cell(row=row_idx, column=6).value = client_data['ca_2024_euros']
                    
                    # Colonne G (7) : CA 2024 %
                    if 'ca_2024_pct' in client_data and client_data['ca_2024_pct'] is not None:
                        ws.cell(row=row_idx, column=7).value = client_data['ca_2024_pct']
                    
                    # Colonne H (8) : CA 2025 €
                    if 'ca_2025_euros' in client_data and client_data['ca_2025_euros'] is not None:
                        ws.cell(row=row_idx, column=8).value = client_data['ca_2025_euros']
                    
                    # Colonne I (9) : CA 2025 %
                    if 'ca_2025_pct' in client_data and client_data['ca_2025_pct'] is not None:
                        ws.cell(row=row_idx, column=9).value = client_data['ca_2025_pct']
                    
                    # Colonne J (10) : Delta CA
                    if 'delta_ca' in client_data and client_data['delta_ca'] is not None:
                        ws.cell(row=row_idx, column=10).value = client_data['delta_ca']
                    
                    # Colonne K (11) : Prévisionnel CA 2025
                    if 'previsionnel_ca' in client_data and client_data['previsionnel_ca'] is not None:
                        ws.cell(row=row_idx, column=11).value = client_data['previsionnel_ca']
                    
                    clients_updated += 1
                else:
                    clients_not_found.append(client_name)
        
        print(f"   ✓ {clients_updated} clients mis à jour dans le template")
        
        if clients_not_found and len(clients_not_found) <= 10:
            print(f"   ⚠️ {len(clients_not_found)} clients du template non trouvés dans les CSV :")
            for client in clients_not_found[:10]:
                print(f"      - {client}")
        
        # 5. Sauvegarder le fichier
        output_filename = f"Evolution_missionnement_rempli_Construction.xlsx"
        
        # Sauvegarder avec openpyxl
        wb.save(output_filename)
        
        # Vérifier que le fichier a été créé
        if os.path.exists(output_filename):
            file_size = os.path.getsize(output_filename) / 1024  # Taille en KB
            print(f"\n✅ Fichier sauvegardé : {output_filename}")
            print(f"   Taille : {file_size:.2f} KB")
        else:
            print(f"\n❌ Erreur : Le fichier {output_filename} n'a pas pu être créé")
            return
        
        # 6. Afficher un résumé
        print("\n" + "=" * 60)
        print("RÉSUMÉ DE L'EXÉCUTION")
        print("=" * 60)
        print(f"Clients traités : {clients_updated}")
        print(f"Fichier de sortie : {output_filename}")
        
        # Afficher quelques exemples de données
        if len(data_dict) > 0:
            print("\n📊 Échantillon des données traitées :")
            sample_clients = list(data_dict.keys())[:3]
            for client in sample_clients:
                if client in data_dict:
                    print(f"\n   {client}:")
                    data = data_dict[client]
                    if 'missions_2024' in data:
                        print(f"     Missions 2024: {data['missions_2024']}")
                    if 'missions_2025' in data:
                        print(f"     Missions 2025: {data['missions_2025']}")
                    if 'ca_2024_euros' in data and data['ca_2024_euros']:
                        print(f"     CA 2024: {data['ca_2024_euros']:,} €".replace(',', ' '))
        
        print("\n✨ Script exécuté avec succès !")
        
    except FileNotFoundError as e:
        print(f"\n❌ Erreur : Fichier non trouvé - {e}")
        print("Vérifiez que tous les fichiers sont dans le même dossier que ce script :")
        print("  - Evolution_missionnement.xlsx")
        print("  - CA_Construction.csv")
        print("  - Missions_Construction.csv")
    except PermissionError as e:
        print(f"\n❌ Erreur : Permission refusée - {e}")
        print("Assurez-vous que le fichier Excel n'est pas ouvert dans un autre programme")
    except Exception as e:
        print(f"\n❌ Erreur inattendue : {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    main()