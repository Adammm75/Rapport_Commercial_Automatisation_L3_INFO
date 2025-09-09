#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script pour remplir les lignes 84 à 115 du fichier Evolution_missionnement_Globaux.xlsx
avec les données des fichiers CA.csv et Missions.csv
"""

import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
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
    
    value_str = str(value).strip()
    if value_str == '' or value_str.lower() in ['nan', 'null', 'none']:
        return 0
    
    # Remplacer la virgule par un point et supprimer les espaces et caractères non numériques
    value_str = value_str.replace(',', '.').replace(' ', '').replace('\xa0', '')
    
    # Supprimer les caractères non numériques sauf le point et le signe moins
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
            print(f"❌ Impossible de lire CA.csv")
            return pd.DataFrame()
        
        # Nettoyer les noms de colonnes
        ca_df.columns = ca_df.columns.str.strip()
        
        # Convertir les valeurs numériques
        ca_df['CA 2024_num'] = ca_df.get('CA 2024', pd.Series()).apply(convert_french_number)
        ca_df['CA 2025_num'] = ca_df.get('CA 2025', pd.Series()).apply(convert_french_number)
        ca_df['Prévision CA 2025_num'] = ca_df.get('Prévision CA 2025', pd.Series()).apply(convert_french_number)
        ca_df['Delta 2024/2025_num'] = ca_df.get('Delta 2024/2025', pd.Series()).apply(convert_french_number)
        ca_df['CA% 2024_num'] = ca_df.get('CA% 2024', pd.Series()).apply(convert_percentage)
        ca_df['CA% 2025_num'] = ca_df.get('CA% 2025', pd.Series()).apply(convert_percentage)
        
        # Nettoyer la colonne Clients
        if 'Clients' in ca_df.columns:
            ca_df['Clients'] = ca_df['Clients'].fillna('').astype(str).str.strip()
            ca_df = ca_df[ca_df['Clients'] != '']
            ca_df = ca_df[ca_df['Clients'] != 'nan']
        
        return ca_df
    except Exception as e:
        print(f"❌ Erreur lors du chargement de CA.csv: {e}")
        return pd.DataFrame()

def load_missions_data(filepath='Missions.csv'):
    """
    Charge les données du fichier Missions.csv
    """
    try:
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
            print(f"❌ Impossible de lire Missions.csv")
            return pd.DataFrame()
        
        # Nettoyer les colonnes
        missions_df.columns = missions_df.columns.str.strip()
        
        # Remplacer les valeurs manquantes par 0
        missions_df['Delta2024/2025'] = missions_df.get('Delta2024/2025', pd.Series()).fillna(0)
        missions_df['Prévisionnel 2025'] = missions_df.get('Prévisionnel 2025', pd.Series()).fillna(0)
        missions_df['Dossier 2024'] = missions_df.get('Dossier 2024', pd.Series()).fillna(0)
        missions_df['Dossier 2025'] = missions_df.get('Dossier 2025', pd.Series()).fillna(0)
        
        # Nettoyer la colonne Clients
        if 'Clients' in missions_df.columns:
            missions_df['Clients'] = missions_df['Clients'].fillna('').astype(str).str.strip()
            missions_df = missions_df[missions_df['Clients'] != '']
            missions_df = missions_df[missions_df['Clients'] != 'nan']
        
        return missions_df
    except Exception as e:
        print(f"❌ Erreur lors du chargement de Missions.csv: {e}")
        return pd.DataFrame()

def fill_lines_84_115(excel_file='Evolution_missionnement_Globaux.xlsx'):
    """
    Remplit les lignes 84 à 115 du fichier Excel avec les données des CSV
    """
    try:
        # Charger les données
        print("\n📊 Chargement des données...")
        ca_data = load_ca_data()
        missions_data = load_missions_data()
        
        if ca_data.empty and missions_data.empty:
            print("❌ Aucune donnée à traiter")
            return False
        
        # Créer un dictionnaire combiné des données
        data_by_client = {}
        
        # Ajouter les données de CA.csv
        print(f"📈 Traitement des données CA ({len(ca_data)} lignes)...")
        for idx, row in ca_data.iterrows():
            client = row.get('Clients', '')
            if client and str(client).strip() not in ['', 'nan']:
                client = str(client).strip()
                if client not in data_by_client:
                    data_by_client[client] = {}
                
                data_by_client[client]['CA_2024'] = row.get('CA 2024_num', 0)
                data_by_client[client]['CA_2024_pct'] = row.get('CA% 2024_num', 0)
                data_by_client[client]['CA_2025'] = row.get('CA 2025_num', 0)
                data_by_client[client]['CA_2025_pct'] = row.get('CA% 2025_num', 0)
                data_by_client[client]['Delta_CA'] = row.get('Delta 2024/2025_num', 0)
                data_by_client[client]['Prevision_CA'] = row.get('Prévision CA 2025_num', 0)
        
        # Ajouter les données de Missions.csv
        print(f"📋 Traitement des données Missions ({len(missions_data)} lignes)...")
        for idx, row in missions_data.iterrows():
            client = row.get('Clients', '')
            if client and str(client).strip() not in ['', 'nan']:
                client = str(client).strip()
                if client not in data_by_client:
                    data_by_client[client] = {}
                
                data_by_client[client]['Dossier_2024'] = row.get('Dossier 2024', 0)
                data_by_client[client]['Dossier_2025'] = row.get('Dossier 2025', 0)
                data_by_client[client]['Delta_Missions'] = row.get('Delta2024/2025', 0)
                data_by_client[client]['Previsionnel_Missions'] = row.get('Prévisionnel 2025', 0)
        
        print(f"✓ {len(data_by_client)} clients uniques trouvés")
        
        # Charger le fichier Excel
        print(f"\n📝 Ouverture du fichier Excel: {excel_file}")
        wb = load_workbook(excel_file)
        
        # Trouver la feuille à utiliser
        if 'Globaux' in wb.sheetnames:
            ws = wb['Globaux']
            print("✓ Utilisation de la feuille 'Globaux'")
        else:
            ws = wb.active
            print(f"✓ Utilisation de la feuille active: {ws.title}")
        
        # Paramètres de remplissage
        START_ROW = 84
        END_ROW = 115
        MAX_CLIENTS = END_ROW - START_ROW + 1  # 32 clients max
        
        print(f"\n📋 Remplissage des lignes {START_ROW} à {END_ROW} ({MAX_CLIENTS} lignes disponibles)")
        
        # Style pour les valeurs négatives
        red_fill = PatternFill(start_color="FFE0E0", end_color="FFE0E0", fill_type="solid")
        
        # Trier les clients par ordre alphabétique et prendre les premiers
        sorted_clients = sorted(data_by_client.items())[:MAX_CLIENTS]
        
        current_row = START_ROW
        clients_written = 0
        
        for client, data in sorted_clients:
            if current_row > END_ROW:
                break
                
            try:
                print(f"   Ligne {current_row}: {client}")
                
                # Colonne A: Nom du client
                ws[f'A{current_row}'] = client
                
                # SECTION NOMBRE DE MISSIONS (Colonnes B à E)
                # Colonne B: Dossier 2024
                cell = ws[f'B{current_row}']
                value = data.get('Dossier_2024', 0)
                cell.value = int(value) if value else 0
                if cell.value < 0:
                    cell.fill = red_fill
                
                # Colonne C: Dossier 2025
                cell = ws[f'C{current_row}']
                value = data.get('Dossier_2025', 0)
                cell.value = int(value) if value else 0
                if cell.value < 0:
                    cell.fill = red_fill
                
                # Colonne D: Delta Missions 2024/2025
                cell = ws[f'D{current_row}']
                value = data.get('Delta_Missions', 0)
                cell.value = int(value) if value else 0
                if cell.value < 0:
                    cell.fill = red_fill
                
                # Colonne E: Prévisionnel Missions 2025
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
        
        # Vider les lignes restantes si nécessaire
        while current_row <= END_ROW:
            for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']:
                ws[f'{col}{current_row}'].value = None
            current_row += 1
        
        print(f"✓ {clients_written} clients écrits dans les lignes {START_ROW}-{END_ROW}")
        
        # Créer le nom de fichier de sortie
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        output_file = f'Evolution_missionnement_Globaux_Finale.xlsx'
        
        # Sauvegarder le fichier
        print(f"\n💾 Sauvegarde du fichier: {output_file}")
        wb.save(output_file)
        wb.close()
        
        print(f"✅ Fichier mis à jour avec succès: {output_file}")
        print(f"   - Lignes remplies: {START_ROW} à {START_ROW + clients_written - 1}")
        print(f"   - {clients_written} clients traités")
        print(f"   - Données CA: {len(ca_data)} lignes source")
        print(f"   - Données Missions: {len(missions_data)} lignes source")
        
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
    print("="*70)
    print("🎯 SCRIPT DE REMPLISSAGE LIGNES 84-115")
    print("   Evolution_missionnement_Globaux.xlsx")
    print("="*70)
    print(f"📅 Date d'exécution: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    
    # Vérifier que les fichiers existent
    files_to_check = ['CA.csv', 'Missions.csv', 'Evolution_missionnement_Globaux.xlsx']
    all_files_exist = True
    
    print("\n📁 Vérification des fichiers...")
    for file in files_to_check:
        if os.path.exists(file):
            size = os.path.getsize(file)
            print(f"  ✓ {file} trouvé ({size:,} octets)")
        else:
            print(f"  ❌ {file} manquant")
            all_files_exist = False
    
    if not all_files_exist:
        print("\n⚠️  Certains fichiers sont manquants.")
        print("Assurez-vous que les fichiers suivants sont dans le même dossier:")
        for file in files_to_check:
            print(f"  - {file}")
        return
    
    # Exécuter le remplissage
    success = fill_lines_84_115()
    
    if success:
        print("\n✨ Traitement terminé avec succès!")
        print("📊 Les lignes 84 à 115 ont été remplies avec les données des fichiers CSV")
    else:
        print("\n❌ Le traitement a échoué. Vérifiez les messages d'erreur ci-dessus.")
    
    print("\n" + "="*70)

if __name__ == "__main__":
    main()