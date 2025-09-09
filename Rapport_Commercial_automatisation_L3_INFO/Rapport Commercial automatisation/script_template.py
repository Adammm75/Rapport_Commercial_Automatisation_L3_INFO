#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script d'automatisation pour remplir le template Excel Evolution_missionnement.xlsx
avec les données de CA.csv et Missions.csv
VERSION CORRIGÉE - Problèmes de remplissage résolus
"""

import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, Color
from openpyxl.utils import get_column_letter
import os
from datetime import datetime
import warnings
import re
warnings.filterwarnings('ignore')

def convert_french_number(value):
    """
    Convertit un nombre au format français (virgule comme séparateur décimal) en float
    """
    if pd.isna(value) or value == '' or value is None:
        return 0
    
    if isinstance(value, (int, float)):
        return float(value)
    
    # Convertir string en nombre
    value_str = str(value).strip()
    if value_str == '' or value_str.lower() in ['nan', 'null', 'none']:
        return 0
    
    # Remplacer la virgule par un point et supprimer les espaces et caractères non numériques
    value_str = value_str.replace(',', '.').replace(' ', '').replace('\xa0', '')
    
    # Supprimer les caractères non numériques sauf le point et le signe moins
    import re
    value_str = re.sub(r'[^\d\.\-]', '', value_str)
    
    try:
        return float(value_str)
    except:
        print(f"⚠️  Impossible de convertir: '{value}' -> Utilisation de 0")
        return 0

def convert_percentage(value):
    """
    Convertit un pourcentage au format français en float
    """
    if pd.isna(value) or value == '' or value is None:
        return 0
    
    value_str = str(value).strip()
    if value_str == '' or value_str.lower() in ['nan', 'null', 'none']:
        return 0
    
    # Supprimer le symbole % et convertir
    value_str = value_str.replace('%', '').replace(',', '.').replace(' ', '').replace('\xa0', '')
    
    try:
        return float(value_str)
    except:
        print(f"⚠️  Impossible de convertir le pourcentage: '{value}' -> Utilisation de 0")
        return 0

def load_ca_data(filepath='CA.csv'):
    """
    Charge les données du fichier CA.csv
    """
    try:
        # Essayer plusieurs encodages
        encodings = ['utf-8', 'utf-8-sig', 'latin-1', 'cp1252']
        ca_df = None
        
        for encoding in encodings:
            try:
                ca_df = pd.read_csv(filepath, encoding=encoding)
                print(f"✓ Fichier CA.csv chargé avec l'encodage {encoding}: {len(ca_df)} lignes")
                break
            except UnicodeDecodeError:
                continue
        
        if ca_df is None:
            print(f"❌ Impossible de lire CA.csv avec les encodages testés")
            return pd.DataFrame()
        
        # Afficher les colonnes pour debug
        print(f"📋 Colonnes dans CA.csv: {list(ca_df.columns)}")
        print(f"📋 Aperçu des données CA:")
        print(ca_df.head(3).to_string())
        
        # Nettoyer les noms de colonnes
        ca_df.columns = ca_df.columns.str.strip()
        
        # Vérifier que toutes les colonnes nécessaires existent
        required_columns = ['Clients', 'CA 2024', 'CA 2025', 'Prévision CA 2025', 'Delta 2024/2025', 'CA% 2024', 'CA% 2025']
        missing_columns = [col for col in required_columns if col not in ca_df.columns]
        
        if missing_columns:
            print(f"⚠️  Colonnes manquantes dans CA.csv: {missing_columns}")
            print(f"Colonnes disponibles: {list(ca_df.columns)}")
        
        # Convertir les valeurs numériques du format français
        if 'CA 2024' in ca_df.columns:
            ca_df['CA 2024_num'] = ca_df['CA 2024'].apply(convert_french_number)
        else:
            ca_df['CA 2024_num'] = 0
            
        if 'CA 2025' in ca_df.columns:
            ca_df['CA 2025_num'] = ca_df['CA 2025'].apply(convert_french_number)
        else:
            ca_df['CA 2025_num'] = 0
            
        if 'Prévision CA 2025' in ca_df.columns:
            ca_df['Prévision CA 2025_num'] = ca_df['Prévision CA 2025'].apply(convert_french_number)
        else:
            ca_df['Prévision CA 2025_num'] = 0
            
        if 'Delta 2024/2025' in ca_df.columns:
            ca_df['Delta 2024/2025_num'] = ca_df['Delta 2024/2025'].apply(convert_french_number)
        else:
            ca_df['Delta 2024/2025_num'] = 0
            
        if 'CA% 2024' in ca_df.columns:
            ca_df['CA% 2024_num'] = ca_df['CA% 2024'].apply(convert_percentage)
        else:
            ca_df['CA% 2024_num'] = 0
            
        if 'CA% 2025' in ca_df.columns:
            ca_df['CA% 2025_num'] = ca_df['CA% 2025'].apply(convert_percentage)
        else:
            ca_df['CA% 2025_num'] = 0
        
        # Nettoyer la colonne Clients
        if 'Clients' in ca_df.columns:
            ca_df['Clients'] = ca_df['Clients'].fillna('').astype(str).str.strip()
            # Supprimer les lignes avec des clients vides
            ca_df = ca_df[ca_df['Clients'] != '']
            ca_df = ca_df[ca_df['Clients'] != 'nan']
            print(f"✓ {len(ca_df)} clients valides trouvés dans CA.csv")
        
        return ca_df
    except Exception as e:
        print(f"❌ Erreur lors du chargement de CA.csv: {e}")
        import traceback
        traceback.print_exc()
        return pd.DataFrame()

def load_missions_data(filepath='Missions.csv'):
    """
    Charge les données du fichier Missions.csv
    """
    try:
        # Essayer plusieurs encodages
        encodings = ['utf-8', 'utf-8-sig', 'latin-1', 'cp1252']
        missions_df = None
        
        for encoding in encodings:
            try:
                missions_df = pd.read_csv(filepath, encoding=encoding)
                print(f"✓ Fichier Missions.csv chargé avec l'encodage {encoding}: {len(missions_df)} lignes")
                break
            except UnicodeDecodeError:
                continue
        
        if missions_df is None:
            print(f"❌ Impossible de lire Missions.csv avec les encodages testés")
            return pd.DataFrame()
        
        # Afficher les colonnes pour debug
        print(f"📋 Colonnes dans Missions.csv: {list(missions_df.columns)}")
        print(f"📋 Aperçu des données Missions:")
        print(missions_df.head(3).to_string())
        
        # Nettoyer les colonnes
        missions_df.columns = missions_df.columns.str.strip()
        
        # Remplacer les valeurs manquantes par 0
        if 'Delta2024/2025' in missions_df.columns:
            missions_df['Delta2024/2025'] = missions_df['Delta2024/2025'].fillna(0)
        if 'Prévisionnel 2025' in missions_df.columns:
            missions_df['Prévisionnel 2025'] = missions_df['Prévisionnel 2025'].fillna(0)
        if 'Dossier 2024' in missions_df.columns:
            missions_df['Dossier 2024'] = missions_df['Dossier 2024'].fillna(0)
        if 'Dossier 2025' in missions_df.columns:
            missions_df['Dossier 2025'] = missions_df['Dossier 2025'].fillna(0)
        
        # Nettoyer la colonne Clients
        if 'Clients' in missions_df.columns:
            missions_df['Clients'] = missions_df['Clients'].fillna('').astype(str).str.strip()
            # Supprimer les lignes avec des clients vides
            missions_df = missions_df[missions_df['Clients'] != '']
            missions_df = missions_df[missions_df['Clients'] != 'nan']
            print(f"✓ {len(missions_df)} clients valides trouvés dans Missions.csv")
        
        return missions_df
    except Exception as e:
        print(f"❌ Erreur lors du chargement de Missions.csv: {e}")
        import traceback
        traceback.print_exc()
        return pd.DataFrame()

def fill_excel_template(template_path='Evolution_missionnement.xlsx', 
                        output_path='Evolution_missionnement_Globaux.xlsx'):
    """
    Remplit le template Excel avec les données des CSV
    """
    try:
        # Charger les données
        print("\n📊 Chargement des données...")
        ca_data = load_ca_data()
        missions_data = load_missions_data()
        
        if ca_data.empty and missions_data.empty:
            print("❌ Aucune donnée à traiter")
            return False
        
        # Charger le workbook Excel
        print("\n📝 Ouverture du template Excel...")
        wb = load_workbook(template_path)
        
        # Afficher toutes les feuilles disponibles
        print(f"📋 Feuilles disponibles: {wb.sheetnames}")
        
        # Vérifier si la feuille 'Globaux' existe
        if 'Globaux' not in wb.sheetnames:
            print("❌ La feuille 'Globaux' n'existe pas dans le template")
            print("Feuilles disponibles:", wb.sheetnames)
            # Essayer la première feuille
            if wb.sheetnames:
                sheet_name = wb.sheetnames[0]
                print(f"🔄 Utilisation de la feuille: {sheet_name}")
                ws = wb[sheet_name]
            else:
                print("❌ Aucune feuille disponible")
                return False
        else:
            ws = wb['Globaux']
            print("✓ Feuille 'Globaux' trouvée")
        
        # Créer un dictionnaire pour mapper les clients avec toutes leurs données
        data_by_client = {}
        
        # Ajouter les données de CA.csv
        print(f"\n📈 Traitement des données CA ({len(ca_data)} lignes)...")
        ca_processed = 0
        for idx, row in ca_data.iterrows():
            client = row['Clients']
            if client and not pd.isna(client) and str(client).strip() != '' and str(client).strip() != 'nan':
                client = str(client).strip()
                if client not in data_by_client:
                    data_by_client[client] = {}
                
                # Données CA (colonnes F à K)
                data_by_client[client]['CA_2024'] = row.get('CA 2024_num', 0)
                data_by_client[client]['CA_2024_pct'] = row.get('CA% 2024_num', 0)
                data_by_client[client]['CA_2025'] = row.get('CA 2025_num', 0)
                data_by_client[client]['CA_2025_pct'] = row.get('CA% 2025_num', 0)
                data_by_client[client]['Delta_CA'] = row.get('Delta 2024/2025_num', 0)
                data_by_client[client]['Prevision_CA'] = row.get('Prévision CA 2025_num', 0)
                ca_processed += 1
        
        print(f"✓ {ca_processed} clients CA traités")
        
        # Ajouter les données de Missions.csv
        print(f"\n📋 Traitement des données Missions ({len(missions_data)} lignes)...")
        missions_processed = 0
        for idx, row in missions_data.iterrows():
            client = row['Clients']
            if client and not pd.isna(client) and str(client).strip() != '' and str(client).strip() != 'nan':
                client = str(client).strip()
                if client not in data_by_client:
                    data_by_client[client] = {}
                
                # Données Missions (colonnes B à E)
                data_by_client[client]['Dossier_2024'] = row.get('Dossier 2024', 0)
                data_by_client[client]['Dossier_2025'] = row.get('Dossier 2025', 0)
                data_by_client[client]['Delta_Missions'] = row.get('Delta2024/2025', 0)
                data_by_client[client]['Previsionnel_Missions'] = row.get('Prévisionnel 2025', 0)
                missions_processed += 1
        
        print(f"✓ {missions_processed} clients Missions traités")
        
        # Afficher quelques exemples de données
        print(f"\n📊 Résumé: {len(data_by_client)} clients uniques trouvés")
        if data_by_client:
            print("📝 Exemples de clients et données:")
            for i, (client, data) in enumerate(list(data_by_client.items())[:3]):
                print(f"   {i+1}. {client}: {list(data.keys())}")
        
        # Ligne de départ pour les données (après les en-têtes)
        start_row = 4
        current_row = start_row
        
        # Créer le style de remplissage pour les valeurs négatives
        red_fill = PatternFill(start_color="FFE0E0", end_color="FFE0E0", fill_type="solid")
        
        print(f"\n📋 Remplissage des données Excel à partir de la ligne {start_row}...")
        
        # Remplir les données pour chaque client
        clients_written = 0
        for client, data in sorted(data_by_client.items()):
            try:
                # Colonne A: Nom du client
                ws[f'A{current_row}'] = client
                print(f"   Ligne {current_row}: {client}")
                
                # SECTION NOMBRE DE MISSIONS (Colonnes B à E)
                # Colonne B: Année 2024 (Dossier 2024)
                cell = ws[f'B{current_row}']
                value = data.get('Dossier_2024', 0)
                cell.value = int(value) if value else 0
                if cell.value < 0:
                    cell.fill = red_fill
                
                # Colonne C: Année 2025 (Dossier 2025)
                cell = ws[f'C{current_row}']
                value = data.get('Dossier_2025', 0)
                cell.value = int(value) if value else 0
                if cell.value < 0:
                    cell.fill = red_fill
                
                # Colonne D: Delta 2024/2025 (Missions)
                cell = ws[f'D{current_row}']
                value = data.get('Delta_Missions', 0)
                cell.value = int(value) if value else 0
                if cell.value < 0:
                    cell.fill = red_fill
                
                # Colonne E: Prévisionnel 2025 (Missions)
                cell = ws[f'E{current_row}']
                value = data.get('Previsionnel_Missions', 0)
                cell.value = int(value) if value else 0
                if cell.value < 0:
                    cell.fill = red_fill
                
                # SECTION CA (Colonnes F à K)
                # Colonne F: CA 2024 €
                cell = ws[f'F{current_row}']
                value = data.get('CA_2024', 0)
                cell.value = int(round(value, 0)) if value else 0
                cell.number_format = '#,##0 €'
                if cell.value < 0:
                    cell.fill = red_fill
                
                # Colonne G: CA 2024 %
                cell = ws[f'G{current_row}']
                value = data.get('CA_2024_pct', 0)
                if value and value != 0:
                    cell.value = round(value, 2) / 100
                    cell.number_format = '0.##%'
                else:
                    cell.value = 0
                    cell.number_format = '0%'
                if value < 0:
                    cell.fill = red_fill
                
                # Colonne H: CA 2025 €
                cell = ws[f'H{current_row}']
                value = data.get('CA_2025', 0)
                cell.value = int(round(value, 0)) if value else 0
                cell.number_format = '#,##0 €'
                if cell.value < 0:
                    cell.fill = red_fill
                
                # Colonne I: CA 2025 %
                cell = ws[f'I{current_row}']
                value = data.get('CA_2025_pct', 0)
                if value and value != 0:
                    cell.value = round(value, 2) / 100
                    cell.number_format = '0.##%'
                else:
                    cell.value = 0
                    cell.number_format = '0%'
                if value < 0:
                    cell.fill = red_fill
                
                # Colonne J: Delta CA 2024/2025
                cell = ws[f'J{current_row}']
                value = data.get('Delta_CA', 0)
                cell.value = int(round(value, 0)) if value else 0
                cell.number_format = '#,##0 €'
                if cell.value < 0:
                    cell.fill = red_fill
                
                # Colonne K: Prévisionnel CA 2025
                cell = ws[f'K{current_row}']
                value = data.get('Prevision_CA', 0)
                cell.value = int(round(value, 0)) if value else 0
                cell.number_format = '#,##0 €'
                if cell.value < 0:
                    cell.fill = red_fill
                
                current_row += 1
                clients_written += 1
                
            except Exception as e:
                print(f"⚠️  Erreur lors du traitement du client {client}: {e}")
                current_row += 1
                continue
        
        print(f"✓ {clients_written} clients écrits dans Excel")
        
        # Ajouter une ligne de total avec formules
        total_row = current_row
        last_data_row = current_row - 1
        
        if last_data_row >= start_row:
            print(f"📊 Ajout des totaux à la ligne {total_row}")
            
            # Colonne A: TOTAL
            ws[f'A{total_row}'] = 'TOTAL'
            
            # Formules pour les totaux - NOMBRE DE MISSIONS (B-E)
            ws[f'B{total_row}'] = f'=SUM(B{start_row}:B{last_data_row})'
            ws[f'C{total_row}'] = f'=SUM(C{start_row}:C{last_data_row})'
            ws[f'D{total_row}'] = f'=SUM(D{start_row}:D{last_data_row})'
            ws[f'E{total_row}'] = f'=SUM(E{start_row}:E{last_data_row})'
            
            # Formules pour les totaux - CA (F-K)
            ws[f'F{total_row}'] = f'=SUM(F{start_row}:F{last_data_row})'
            ws[f'G{total_row}'] = f'=SUM(G{start_row}:G{last_data_row})'
            ws[f'H{total_row}'] = f'=SUM(H{start_row}:H{last_data_row})'
            ws[f'I{total_row}'] = f'=SUM(I{start_row}:I{last_data_row})'
            ws[f'J{total_row}'] = f'=SUM(J{start_row}:J{last_data_row})'
            ws[f'K{total_row}'] = f'=SUM(K{start_row}:K{last_data_row})'
            
            # Appliquer les formats
            ws[f'F{total_row}'].number_format = '#,##0 €'
            ws[f'G{total_row}'].number_format = '0.##%'
            ws[f'H{total_row}'].number_format = '#,##0 €'
            ws[f'I{total_row}'].number_format = '0.##%'
            ws[f'J{total_row}'].number_format = '#,##0 €'
            ws[f'K{total_row}'].number_format = '#,##0 €'
        
        # Sauvegarder le fichier
        print(f"\n💾 Sauvegarde du fichier: {output_path}")
        wb.save(output_path)
        wb.close()
        
        print(f"✅ Fichier généré avec succès: {output_path}")
        print(f"   - {len(data_by_client)} clients uniques traités")
        print(f"   - {clients_written} clients écrits dans Excel")
        print(f"   - Données CA: {ca_processed} clients")
        print(f"   - Données Missions: {missions_processed} clients")
        print(f"   - Ligne de TOTAL ajoutée à la ligne {total_row}")
        
        return True
        
    except Exception as e:
        print(f"❌ Erreur lors du traitement: {e}")
        import traceback
        traceback.print_exc()
        return False

def main():
    """
    Fonction principale
    """
    print("="*60)
    print("🚀 SCRIPT D'AUTOMATISATION EXCEL - EVOLUTION MISSIONNEMENT")
    print("   VERSION CORRIGÉE - Diagnostics améliorés")
    print("="*60)
    print(f"📅 Date d'exécution: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    
    # Vérifier que les fichiers existent
    files_to_check = ['CA.csv', 'Missions.csv', 'Evolution_missionnement.xlsx']
    all_files_exist = True
    
    print("\n📁 Vérification des fichiers...")
    for file in files_to_check:
        if os.path.exists(file):
            size = os.path.getsize(file)
            print(f"  ✓ {file} trouvé ({size} octets)")
        else:
            print(f"  ❌ {file} manquant")
            all_files_exist = False
    
    if not all_files_exist:
        print("\n⚠️  Certains fichiers sont manquants.")
        print("Assurez-vous que les fichiers suivants sont dans le même dossier:")
        print("  - CA.csv")
        print("  - Missions.csv") 
        print("  - Evolution_missionnement.xlsx")
        return
    
    # Nom du fichier de sortie
    output_filename = 'Evolution_missionnement_Globaux.xlsx'
    
    # Exécuter le remplissage
    success = fill_excel_template(output_path=output_filename)
    
    if success:
        print("\n✨ Traitement terminé avec succès!")
        print(f"📊 Le fichier rempli a été sauvegardé: {output_filename}")
        
        # Vérifier la taille du fichier de sortie
        if os.path.exists(output_filename):
            size = os.path.getsize(output_filename)
            print(f"📏 Taille du fichier généré: {size} octets")
    else:
        print("\n❌ Le traitement a échoué. Vérifiez les messages d'erreur ci-dessus.")
    
    print("\n" + "="*60)

if __name__ == "__main__":
    main()