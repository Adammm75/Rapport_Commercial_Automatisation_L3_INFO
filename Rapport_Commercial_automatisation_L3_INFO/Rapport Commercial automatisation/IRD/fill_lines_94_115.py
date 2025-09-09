#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script SIMPLE pour remplir les lignes 94-115
Version simplifiée sans problèmes d'imports
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import os
from datetime import datetime

print("="*70)
print("🚀 SCRIPT SIMPLE - REMPLISSAGE LIGNES 94-115")
print("="*70)

# Fonctions utilitaires
def clean_number(val):
    """Convertit un nombre français en float"""
    if pd.isna(val) or val == '' or val is None:
        return 0
    if isinstance(val, (int, float)):
        return 0 if pd.isna(val) else float(val)
    val_str = str(val).strip().replace(',', '.').replace('%', '').replace(' ', '')
    if val_str == '' or val_str.lower() == 'nan':
        return 0
    try:
        result = float(val_str)
        return 0 if pd.isna(result) else result
    except:
        return 0

def safe_int(val):
    """Convertit en entier sécurisé"""
    try:
        return int(round(float(val), 0)) if val and not pd.isna(val) else 0
    except:
        return 0

# 1. Chercher le fichier Excel
excel_files = [f for f in os.listdir('.') if f.startswith('Evolution_missionnement_IRD_rempli') and f.endswith('.xlsx')]
if not excel_files:
    print("❌ Aucun fichier Evolution_missionnement_IRD_rempli_*.xlsx trouvé")
    exit()

excel_file = sorted(excel_files)[-1]
print(f"📁 Fichier trouvé: {excel_file}")

# 2. Vérifier les CSV
if not os.path.exists('CA_IRD.csv') or not os.path.exists('Missions_IRD.csv'):
    print("❌ Fichiers CSV manquants")
    exit()

print("✅ Tous les fichiers présents")

try:
    # 3. Charger les données CSV
    print("\n📊 Chargement des CSV...")
    ca_df = pd.read_csv('CA_IRD.csv', encoding='utf-8')
    missions_df = pd.read_csv('Missions_IRD.csv', encoding='utf-8')
    
    # Nettoyer les colonnes
    ca_df.columns = ca_df.columns.str.strip()
    missions_df.columns = missions_df.columns.str.strip()
    
    print(f"   ✅ CA: {len(ca_df)} lignes")
    print(f"   ✅ Missions: {len(missions_df)} lignes")
    
    # 4. Créer dictionnaire des données
    print("🔄 Préparation des données...")
    data = {}
    
    # Données CA
    for _, row in ca_df.iterrows():
        client = str(row['Clients']).strip() if row['Clients'] else None
        if client:
            data[client] = {
                'ca_2024': clean_number(row['CA 2024']),
                'ca_pct_2024': clean_number(row['CA% 2024']),
                'ca_2025': clean_number(row['CA 2025']),
                'ca_pct_2025': clean_number(row['CA% 2025']),
                'delta_ca': clean_number(row['Delta 2024/2025']),
                'prev_ca': clean_number(row['Prévision CA 2025'])
            }
    
    # Données Missions
    for _, row in missions_df.iterrows():
        client = str(row['Clients']).strip() if row['Clients'] else None
        if client:
            if client not in data:
                data[client] = {}
            data[client].update({
                'dossier_2024': clean_number(row['Dossier 2024']),
                'dossier_2025': clean_number(row['Dossier 2025']),
                'delta_missions': clean_number(row['Delta2024/2025']),
                'prev_missions': clean_number(row['Prévisionnel 2025'])
            })
    
    print(f"   ✅ {len(data)} clients dans les données")
    
    # 5. Ouvrir Excel
    print(f"\n📝 Ouverture Excel: {excel_file}")
    
    # Test d'accès
    try:
        test_wb = load_workbook(excel_file, read_only=True)
        test_wb.close()
    except PermissionError:
        print("❌ Fichier Excel ouvert! Fermez-le et relancez le script.")
        exit()
    
    wb = load_workbook(excel_file)
    if 'IRD' not in wb.sheetnames:
        print("❌ Onglet IRD non trouvé")
        exit()
    
    ws = wb['IRD']
    print("   ✅ Onglet IRD ouvert")
    
    # 6. Remplir les lignes 94-115
    print("\n🔄 Remplissage lignes 94-115...")
    red_fill = PatternFill(start_color="FFE0E0", end_color="FFE0E0", fill_type="solid")
    
    filled_count = 0
    not_found = []
    
    for row_num in range(94, 116):
        client_cell = ws[f'A{row_num}']
        if client_cell.value and str(client_cell.value).strip() != 'TOTAL':
            client_name = str(client_cell.value).strip()
            print(f"   Ligne {row_num}: {client_name}")
            
            client_data = data.get(client_name, {})
            
            if client_data:
                filled_count += 1
                
                # Missions (B-E)
                vals = [
                    safe_int(client_data.get('dossier_2024', 0)),
                    safe_int(client_data.get('dossier_2025', 0)),
                    safe_int(client_data.get('delta_missions', 0)),
                    safe_int(client_data.get('prev_missions', 0))
                ]
                
                for i, val in enumerate(vals):
                    cell = ws[f'{chr(66+i)}{row_num}']  # B, C, D, E
                    cell.value = val
                    if val < 0:
                        cell.fill = red_fill
                
                # CA (F-K)
                # F: CA 2024 €
                cell = ws[f'F{row_num}']
                val = safe_int(client_data.get('ca_2024', 0))
                cell.value = val
                cell.number_format = '#,##0 €'
                if val < 0:
                    cell.fill = red_fill
                
                # G: CA 2024 %
                cell = ws[f'G{row_num}']
                pct = client_data.get('ca_pct_2024', 0)
                if pct and pct != 0:
                    cell.value = pct / 100
                    cell.number_format = '0.##%'
                else:
                    cell.value = 0
                    cell.number_format = '0%'
                if pct < 0:
                    cell.fill = red_fill
                
                # H: CA 2025 €
                cell = ws[f'H{row_num}']
                val = safe_int(client_data.get('ca_2025', 0))
                cell.value = val
                cell.number_format = '#,##0 €'
                if val < 0:
                    cell.fill = red_fill
                
                # I: CA 2025 %
                cell = ws[f'I{row_num}']
                pct = client_data.get('ca_pct_2025', 0)
                if pct and pct != 0:
                    cell.value = pct / 100
                    cell.number_format = '0.##%'
                else:
                    cell.value = 0
                    cell.number_format = '0%'
                if pct < 0:
                    cell.fill = red_fill
                
                # J: Delta CA €
                cell = ws[f'J{row_num}']
                val = safe_int(client_data.get('delta_ca', 0))
                cell.value = val
                cell.number_format = '#,##0 €'
                if val < 0:
                    cell.fill = red_fill
                
                # K: Prévision CA €
                cell = ws[f'K{row_num}']
                val = safe_int(client_data.get('prev_ca', 0))
                cell.value = val
                cell.number_format = '#,##0 €'
                if val < 0:
                    cell.fill = red_fill
                    
            else:
                not_found.append(client_name)
                print(f"     ⚠️  Pas de données pour: {client_name}")
                
                # Remplir avec des zéros
                for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']:
                    cell = ws[f'{col}{row_num}']
                    cell.value = 0
                    if col in ['F', 'H', 'J', 'K']:
                        cell.number_format = '#,##0 €'
                    elif col in ['G', 'I']:
                        cell.number_format = '0%'
    
    # 7. Mettre à jour TOTAL
    if ws['A115'].value == 'TOTAL':
        print("\n📊 Mise à jour ligne TOTAL...")
        for col in ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']:
            cell = ws[f'{col}115']
            cell.value = f'=SUM({col}4:{col}114)'
            if col in ['F', 'H', 'J', 'K']:
                cell.number_format = '#,##0 €'
            elif col in ['G', 'I']:
                cell.number_format = '0.##%'
    
    # 8. Sauvegarder
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output = f"Evolution_missionnement_IRD.xlsx"
    
    try:
        wb.save(output)
        wb.close()
    except PermissionError:
        import random
        output = f"Evolution_missionnement_IRD.xlsx"
        wb.save(output)
        wb.close()
    
    # 9. Résumé
    print(f"\n✅ TERMINÉ!")
    print(f"📊 Résumé:")
    print(f"   - Clients remplis: {filled_count}")
    print(f"   - Clients non trouvés: {len(not_found)}")
    if not_found:
        print(f"   - Manquants: {', '.join(not_found[:3])}...")
    print(f"   - Fichier créé: {output}")
    
except Exception as e:
    print(f"❌ ERREUR: {e}")
    import traceback
    traceback.print_exc()

print("\n" + "="*70)