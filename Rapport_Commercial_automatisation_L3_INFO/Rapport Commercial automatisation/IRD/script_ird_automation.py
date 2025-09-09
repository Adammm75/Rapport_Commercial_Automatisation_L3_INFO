import pandas as pd
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import os
from datetime import datetime
import warnings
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
    if value_str == '':
        return 0
    
    # Remplacer la virgule par un point et supprimer les espaces
    value_str = value_str.replace(',', '.').replace(' ', '')
    
    try:
        return float(value_str)
    except:
        return 0

def convert_percentage(value):
    """
    Convertit un pourcentage au format français en float
    """
    if pd.isna(value) or value == '' or value is None:
        return 0
    
    value_str = str(value).strip()
    if value_str == '':
        return 0
    
    # Supprimer le symbole % et convertir
    value_str = value_str.replace('%', '').replace(',', '.').strip()
    
    try:
        return float(value_str)
    except:
        return 0

def automatiser_evolution_missionnement():
    """
    Script pour automatiser la mise à jour du fichier Evolution_missionnement.xlsx
    avec les données de CA_IRD.csv et Missions_IRD.csv
    """
    
    # Chemins des fichiers
    template_file = "Evolution_missionnement.xlsx"
    ca_file = "CA_IRD.csv"
    missions_file = "Missions_IRD.csv"
    
    try:
        print("📁 Lecture des fichiers CSV...")
        
        # Lecture du fichier CA_IRD.csv
        ca_df = pd.read_csv(ca_file, sep=',', encoding='utf-8')
        ca_df.columns = ca_df.columns.str.strip()
        print(f"   ✅ CA_IRD.csv lu : {len(ca_df)} lignes")
        
        # Lecture du fichier Missions_IRD.csv
        missions_df = pd.read_csv(missions_file, sep=',', encoding='utf-8')
        missions_df.columns = missions_df.columns.str.strip()
        print(f"   ✅ Missions_IRD.csv lu : {len(missions_df)} lignes")
        
        print("📊 Préparation des données...")
        
        # Nettoyer les données CA (conversion des pourcentages et nombres)
        ca_df['CA 2024_num'] = ca_df['CA 2024'].apply(convert_french_number)
        ca_df['CA 2025_num'] = ca_df['CA 2025'].apply(convert_french_number)
        ca_df['Prévision CA 2025_num'] = ca_df['Prévision CA 2025'].apply(convert_french_number)
        ca_df['Delta 2024/2025_num'] = ca_df['Delta 2024/2025'].apply(convert_french_number)
        ca_df['CA% 2024_num'] = ca_df['CA% 2024'].apply(convert_percentage)
        ca_df['CA% 2025_num'] = ca_df['CA% 2025'].apply(convert_percentage)
        
        # Nettoyer les données Missions
        missions_df['Delta2024/2025'] = missions_df['Delta2024/2025'].fillna(0)
        missions_df['Prévisionnel 2025'] = missions_df['Prévisionnel 2025'].fillna(0)
        missions_df['Dossier 2024'] = missions_df['Dossier 2024'].fillna(0)
        missions_df['Dossier 2025'] = missions_df['Dossier 2025'].fillna(0)
        
        print("📝 Chargement du template Excel...")
        
        # Charger le workbook Excel
        wb = load_workbook(template_file)
        
        # Sélectionner l'onglet IRD
        if 'IRD' not in wb.sheetnames:
            print("❌ Erreur: Onglet 'IRD' non trouvé dans le template")
            return False
        
        ws = wb['IRD']
        print("   ✅ Onglet IRD sélectionné")
        
        print("🔄 Remplissage des données...")
        
        # Créer un dictionnaire pour mapper les clients avec toutes leurs données
        data_by_client = {}
        
        # Ajouter les données de CA_IRD.csv
        for idx, row in ca_df.iterrows():
            client = row['Clients']
            if client and not pd.isna(client):
                if client not in data_by_client:
                    data_by_client[client] = {}
                
                # Données CA (colonnes F à K)
                data_by_client[client]['CA_2024'] = row['CA 2024_num']
                data_by_client[client]['CA_2024_pct'] = row['CA% 2024_num']
                data_by_client[client]['CA_2025'] = row['CA 2025_num']
                data_by_client[client]['CA_2025_pct'] = row['CA% 2025_num']
                data_by_client[client]['Delta_CA'] = row['Delta 2024/2025_num']
                data_by_client[client]['Prevision_CA'] = row['Prévision CA 2025_num']
        
        # Ajouter les données de Missions_IRD.csv
        for idx, row in missions_df.iterrows():
            client = row['Clients']
            if client and not pd.isna(client):
                if client not in data_by_client:
                    data_by_client[client] = {}
                
                # Données Missions (colonnes B à E)
                data_by_client[client]['Dossier_2024'] = row['Dossier 2024']
                data_by_client[client]['Dossier_2025'] = row['Dossier 2025']
                data_by_client[client]['Delta_Missions'] = row['Delta2024/2025']
                data_by_client[client]['Previsionnel_Missions'] = row['Prévisionnel 2025']
        
        # La ligne de départ pour les données (après les en-têtes)
        start_row = 4
        current_row = start_row
        
        # Créer le style de remplissage pour les valeurs négatives
        red_fill = PatternFill(start_color="FFE0E0", end_color="FFE0E0", fill_type="solid")
        
        print(f"📋 Remplissage des données pour {len(data_by_client)} clients...")
        
        # Remplir les données pour chaque client (trié alphabétiquement)
        for client, data in sorted(data_by_client.items()):
            # Colonne A: Nom du client
            ws[f'A{current_row}'] = client
            
            # SECTION NOMBRE DE MISSIONS (Colonnes B à E)
            # Colonne B: Année 2024 (Dossier 2024)
            cell = ws[f'B{current_row}']
            if 'Dossier_2024' in data:
                value = int(data['Dossier_2024'])
                cell.value = value
            else:
                value = 0
                cell.value = 0
            
            if value < 0:
                cell.fill = red_fill
            
            # Colonne C: Année 2025 (Dossier 2025)
            cell = ws[f'C{current_row}']
            if 'Dossier_2025' in data:
                value = int(data['Dossier_2025'])
                cell.value = value
            else:
                value = 0
                cell.value = 0
            
            if value < 0:
                cell.fill = red_fill
            
            # Colonne D: Delta 2024/2025 (Missions)
            cell = ws[f'D{current_row}']
            if 'Delta_Missions' in data:
                value = int(data['Delta_Missions'])
                cell.value = value
            else:
                value = 0
                cell.value = 0
            
            if value < 0:
                cell.fill = red_fill
            
            # Colonne E: Prévisionnel 2025 (Missions)
            cell = ws[f'E{current_row}']
            if 'Previsionnel_Missions' in data:
                value = int(data['Previsionnel_Missions'])
                cell.value = value
            else:
                value = 0
                cell.value = 0
            
            if value < 0:
                cell.fill = red_fill
            
            # SECTION CA (Colonnes F à K)
            # Colonne F: CA 2024 € (sans décimales)
            cell = ws[f'F{current_row}']
            if 'CA_2024' in data:
                value = int(round(data['CA_2024'], 0))
                cell.value = value
            else:
                value = 0
                cell.value = 0
            
            cell.number_format = '#,##0 €'
            if value < 0:
                cell.fill = red_fill
            
            # Colonne G: CA 2024 %
            cell = ws[f'G{current_row}']
            if 'CA_2024_pct' in data and data['CA_2024_pct'] != 0:
                value = data['CA_2024_pct']
                cell.value = round(value, 2) / 100
                cell.number_format = '0.##%'
            else:
                cell.value = 0
                cell.number_format = '0%'
            
            if 'CA_2024_pct' in data and data['CA_2024_pct'] < 0:
                cell.fill = red_fill
            
            # Colonne H: CA 2025 €
            cell = ws[f'H{current_row}']
            if 'CA_2025' in data:
                value = int(round(data['CA_2025'], 0))
                cell.value = value
            else:
                value = 0
                cell.value = 0
            
            cell.number_format = '#,##0 €'
            if value < 0:
                cell.fill = red_fill
            
            # Colonne I: CA 2025 %
            cell = ws[f'I{current_row}']
            if 'CA_2025_pct' in data and data['CA_2025_pct'] != 0:
                value = data['CA_2025_pct']
                cell.value = round(value, 2) / 100
                cell.number_format = '0.##%'
            else:
                cell.value = 0
                cell.number_format = '0%'
            
            if 'CA_2025_pct' in data and data['CA_2025_pct'] < 0:
                cell.fill = red_fill
            
            # Colonne J: Delta CA 2024/2025
            cell = ws[f'J{current_row}']
            if 'Delta_CA' in data:
                value = int(round(data['Delta_CA'], 0))
                cell.value = value
            else:
                value = 0
                cell.value = 0
            
            cell.number_format = '#,##0 €'
            if value < 0:
                cell.fill = red_fill
            
            # Colonne K: Prévisionnel CA 2025
            cell = ws[f'K{current_row}']
            if 'Prevision_CA' in data:
                value = int(round(data['Prevision_CA'], 0))
                cell.value = value
            else:
                value = 0
                cell.value = 0
            
            cell.number_format = '#,##0 €'
            if value < 0:
                cell.fill = red_fill
            
            current_row += 1
        
        # Ajouter une ligne de total avec formules
        total_row = current_row
        last_data_row = current_row - 1
        
        if last_data_row >= start_row:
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
            
            # Appliquer les formats de nombre appropriés
            ws[f'F{total_row}'].number_format = '#,##0 €'
            ws[f'G{total_row}'].number_format = '0.##%'
            ws[f'H{total_row}'].number_format = '#,##0 €'
            ws[f'I{total_row}'].number_format = '0.##%'
            ws[f'J{total_row}'].number_format = '#,##0 €'
            ws[f'K{total_row}'].number_format = '#,##0 €'
        
        print(f"   ✅ {len(data_by_client)} lignes de données remplies")
        
        # Sauvegarder le fichier
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_file = f"Evolution_missionnement_IRD_rempli_{timestamp}.xlsx"
        wb.save(output_file)
        wb.close()
        
        print(f"🎉 Fichier sauvegardé: {output_file}")
        print(f"📈 Résumé:")
        print(f"   - Clients traités: {len(data_by_client)}")
        print(f"   - Données CA intégrées: {len(ca_df)}")
        print(f"   - Données missions intégrées: {len(missions_df)}")
        print(f"   - Ligne de TOTAL ajoutée à la ligne {total_row}")
        
        return True
        
    except Exception as e:
        print(f"❌ Erreur lors de l'exécution: {str(e)}")
        import traceback
        traceback.print_exc()
        return False

def main():
    """
    Fonction principale pour l'automatisation quotidienne
    """
    print("🚀 Démarrage de l'automatisation Evolution Missionnement")
    print("=" * 60)
    
    # Vérifier que tous les fichiers sont présents
    required_files = ["Evolution_missionnement.xlsx", "CA_IRD.csv", "Missions_IRD.csv"]
    missing_files = [f for f in required_files if not os.path.exists(f)]
    
    if missing_files:
        print(f"❌ Fichiers manquants: {', '.join(missing_files)}")
        return
    
    # Exécuter l'automatisation
    success = automatiser_evolution_missionnement()
    
    if success:
        print("=" * 60)
        print("✅ Automatisation terminée avec succès!")
    else:
        print("=" * 60)
        print("❌ Échec de l'automatisation")

if __name__ == "__main__":
    main()