import pandas as pd
import numpy as np
from collections import OrderedDict
from datetime import datetime
import matplotlib.pyplot as plt
import seaborn as sns
import warnings
warnings.filterwarnings('ignore')

# IPython uniquement pour Colab
try:
    from IPython.display import display, HTML, clear_output
except ImportError:
    display = print
    HTML = str
    clear_output = lambda: None


# Configuration mode portable
IN_COLAB = False
print("✅ Mode PORTABLE - Clé USB autonome")


# Configuration visuelle
plt.style.use('seaborn-v0_8-darkgrid')
sns.set_palette("husl")

# ===== FONCTIONS UTILITAIRES =====

def print_section(title, char="=", width=80):
    """Affiche une section formatée"""
    print(f"\n{char * width}")
    print(f"{title:^{width}}")
    print(f"{char * width}\n")

def format_currency(value):
    """Formate un montant en MAD"""
    try:
        return f"{float(value):,.2f} MAD"
    except (ValueError, TypeError):
        return "0.00 MAD"

def get_performance_emoji(percentage):
    """Retourne un emoji selon le pourcentage de réalisation"""
    try:
        pct = float(percentage)
        if pct >= 100:
            return "🎉"
        elif pct >= 90:
            return "✅"
        elif pct >= 80:
            return "⚠️"
        elif pct >= 70:
            return "📊"
        else:
            return "❌"
    except (ValueError, TypeError):
        return "❓"


def debug_montants(df, date_selectionnee):
    """Debug des montants pour vérification"""
    print_section("🔍 DEBUG MONTANTS", "=")

    date_str = date_selectionnee.strftime('%d/%m/%Y')
    total = df[df['Date facture/avoir'] <= date_selectionnee]['Montant vente (réel)'].sum()
    print(f"CA au {date_str}: {format_currency(total)}")

    print("\nPar vendeur:")
    par_vendeur = df[df['Date facture/avoir'] <= date_selectionnee].groupby('Code vendeur')['Montant vente (réel)'].sum().sort_values(ascending=False)
    for v, m in par_vendeur.items():
        print(f"  {v:<25} {format_currency(m)}")

    print("-" * 80)
    print(f"TOTAL: {format_currency(par_vendeur.sum())}")
    print("=" * 80)

# ===== CONFIGURATION =====

TARGETS_VENDEURS = {
    'BOUCHRA': 18_500_000,
    'CHAIMAA': 9_500_000,
    'EL MOUDEN': 7_500_000,
    'LAILA': 8_000_000,
    'ABDELLATIF': 9_500_000,
    'RETAIL & ETAIL': 7_000_000,
}

# Ordre fixe pour l'affichage des marques
TARGETS_MARQUES = OrderedDict([
    ('MSI', 7_000_000),
    ('ADATA', 2_000_000),
    ('EPSON', 17_000_000),
    ('FELLOWES', 2_000_000),
    ('KASPERSKY B2B', 1_500_000),
    ('KASPERSKY B2C', 800_000),
    ('LEXMARK', 5_200_000),
    ('ORAY', 200_000),
    ('PATRIOT', 1_500_000),
    ('RIVACASE', 500_000),
    ('SAMSUNG TV', 3_200_000),
    ('SAMSUNG MONITEUR', 800_000),
    ('SAMSUNG TELEPHONIE', 14_000_000),
    ('WACOM', 500_000),
    ('NJOY', 300_000),
    ('VIEWSONIC', 500_000),
    ('ACER', 3_000_000),
])

TRIMESTRE_ACTUEL = "Q4 2024"

VENDEURS_A_REGROUPER = {
    'RETAIL & ETAIL': ['ZAKARIA', 'ZAKARIA1', 'YOUSSEF']
}

REGLES_REGROUPEMENT_MARQUES = {
    'SAMSUNG TELEPHONIE': {
        'marque': 'SAMSUNG',
        'familles': ['ACCESSOIRE', 'CONNECTIVITE', 'MONTRES CONNECTEES', 'SMARTPHONE ET TABLETTE']
    },
    'SAMSUNG MONITEUR': {
        'marque': 'SAMSUNG',
        'familles': ['MONITEUR']
    },
    'SAMSUNG TV': {
        'marque': 'SAMSUNG',
        'familles': ['IMAGE ET SON']
    },
    'KASPERSKY B2B': {
        'sous_categorie': 'LICENCE KASPERSKY B2B'
    },
    'KASPERSKY B2C': {
        'sous_categorie': 'LICENCE KASPERSKY B2C'
    }
}

COLONNES_REQUISES = [
    'Date facture/avoir',
    'Code vendeur',
    'Nom client',
    'Montant vente (réel)',
    'Des. Marque',
    'Des. Famille',
    'Des. Sous catégorie'
]

# ===== CHARGEMENT DES DONNÉES =====
def upload_file():
    """Upload du fichier Excel en mode portable"""
    print_section("📤 RECHERCHE DU FICHIER", "=")
    try:
        from pathlib import Path
        import os
        
        # Remonter au dossier racine de la clé
        script_dir = Path(__file__).parent
        racine_cle = script_dir.parent
        
        print(f"📂 Dossier du script: {script_dir}")
        print(f"📂 Racine de la clé: {racine_cle}")
        
        # Chercher dans le dossier Data
        data_dir = racine_cle / 'Data'
        if data_dir.exists():
            excel_files = list(data_dir.glob('*.xlsx'))
            if excel_files:
                # Afficher tous les fichiers trouvés
                print(f"\n📊 {len(excel_files)} fichier(s) Excel trouvé(s):\n")
                for i, file in enumerate(excel_files, 1):
                    size_mb = file.stat().st_size / (1024*1024)
                    print(f"   {i}. {file.name} ({size_mb:.1f} MB)")
                
                if len(excel_files) == 1:
                    filename = str(excel_files[0])
                    print(f"\n✅ Fichier sélectionné: {excel_files[0].name}\n")
                    return filename
                else:
                    print("\n💡 Entrez le numéro du fichier à analyser:")
                    choix = input("Numéro: ").strip()
                    if choix.isdigit() and 1 <= int(choix) <= len(excel_files):
                        filename = str(excel_files[int(choix) - 1])
                        print(f"\n✅ Fichier sélectionné: {excel_files[int(choix) - 1].name}\n")
                        return filename
        
        # Chercher dans le dossier Scripts (même dossier que le script)
        excel_files = list(script_dir.glob('*.xlsx'))
        if excel_files:
            filename = str(excel_files[0])
            print(f"✅ Fichier trouvé: {excel_files[0].name}\n")
            return filename
        
        # Demander le chemin manuellement
        print("❌ Aucun fichier Excel trouvé dans le dossier Data!")
        print("\n💡 Options:")
        print("   1. Placez votre fichier Excel dans le dossier Data")
        print("   2. Ou entrez le chemin complet du fichier\n")
        filename = input("Chemin du fichier: ").strip().replace('"', '')
        
        if Path(filename).exists():
            print(f"✅ Fichier trouvé: {Path(filename).name}\n")
            return filename
        else:
            print("❌ Fichier introuvable!")
            input("\nAppuyez sur Entrée pour fermer...")
            return None
            
    except Exception as e:
        print(f"❌ Erreur lors de la recherche: {e}")
        import traceback
        traceback.print_exc()
        input("\nAppuyez sur Entrée pour fermer...")
        return None


def validate_dataframe(df):
    """Valide que le DataFrame contient toutes les colonnes nécessaires"""
    colonnes_manquantes = [col for col in COLONNES_REQUISES if col not in df.columns]
    if colonnes_manquantes:
        print(f"❌ Colonnes manquantes: {', '.join(colonnes_manquantes)}")
        print(f"\n📋 Colonnes disponibles dans le fichier:")
        for col in df.columns:
            print(f"   - {col}")
        return False
    return True

def load_and_clean_data(filename):
    """Charge et nettoie les données avec gestion d'erreurs robuste"""
    print_section("🔄 CHARGEMENT ET NETTOYAGE DES DONNÉES", "-")
    try:
        print("📥 Lecture du fichier Excel...")
        df = pd.read_excel(filename)
        print(f"✅ Données chargées: {len(df)} lignes, {len(df.columns)} colonnes")

        if not validate_dataframe(df):
            return None

        print("\n🧹 Nettoyage des données...")

        df['Date facture/avoir'] = pd.to_datetime(df['Date facture/avoir'], errors='coerce')
        nb_dates_invalides = df['Date facture/avoir'].isna().sum()
        if nb_dates_invalides > 0:
            print(f"   ⚠️  {nb_dates_invalides} dates invalides supprimées")
            df = df.dropna(subset=['Date facture/avoir'])

        df['Code vendeur'] = df['Code vendeur'].astype(str).str.strip().str.upper()
        df['Nom client'] = df['Nom client'].astype(str).str.strip()
        df['Des. Marque'] = df['Des. Marque'].astype(str).str.strip().str.upper()
        df['Des. Famille'] = df['Des. Famille'].astype(str).str.strip().str.upper()
        df['Des. Sous catégorie'] = df['Des. Sous catégorie'].astype(str).str.strip().str.upper()

        df['Montant vente (réel)'] = pd.to_numeric(df['Montant vente (réel)'], errors='coerce')
        nb_montants_invalides = df['Montant vente (réel)'].isna().sum()
        if nb_montants_invalides > 0:
            print(f"   ⚠️  {nb_montants_invalides} montants invalides supprimés")
            df = df.dropna(subset=['Montant vente (réel)'])

        print(f"✅ Données nettoyées: {len(df)} lignes valides")

        print("\n👥 Regroupement des vendeurs...")
        for nouveau_nom, anciens_noms in VENDEURS_A_REGROUPER.items():
            mask = df['Code vendeur'].isin(anciens_noms)
            nb_regroupes = mask.sum()
            if nb_regroupes > 0:
                df.loc[mask, 'Code vendeur'] = nouveau_nom
                print(f"   ✓ {', '.join(anciens_noms)} → {nouveau_nom} ({nb_regroupes} lignes)")

        print("\n🔄 Regroupement des marques...")
        df['Marque_Regroupee'] = df['Des. Marque'].copy()
        for nouvelle_marque, regles in REGLES_REGROUPEMENT_MARQUES.items():
            if 'sous_categorie' in regles:
                mask = df['Des. Sous catégorie'] == regles['sous_categorie']
            else:
                mask = (df['Des. Marque'] == regles['marque']) & df['Des. Famille'].isin(regles['familles'])
            nb_lignes = mask.sum()
            if nb_lignes > 0:
                df.loc[mask, 'Marque_Regroupee'] = nouvelle_marque
                print(f"   ✓ {nouvelle_marque}: {nb_lignes} lignes")

        df = df.sort_values(['Code vendeur', 'Date facture/avoir']).reset_index(drop=True)

        marques_uniques = sorted(df['Marque_Regroupee'].unique())
        print(f"\n📦 {len(marques_uniques)} marques regroupées")
        print(f"👥 {df['Code vendeur'].nunique()} vendeurs")
        print(f"📅 Période: {df['Date facture/avoir'].min().strftime('%d/%m/%Y')} → {df['Date facture/avoir'].max().strftime('%d/%m/%Y')}")

        return df

    except FileNotFoundError:
        print(f"❌ Fichier introuvable: {filename}")
        return None
    except Exception as e:
        print(f"❌ Erreur lors du chargement: {e}")
        import traceback
        traceback.print_exc()
        return None

def select_date(df):
    """Permet de sélectionner une date spécifique avec validation"""
    print_section("📅 SÉLECTION DE LA DATE", "=")
    try:
        dates_disponibles = sorted(df['Date facture/avoir'].unique(), reverse=True)

        print(f"📊 {len(dates_disponibles)} dates disponibles dans le fichier:")
        print(f"   Première date: {dates_disponibles[-1].strftime('%d/%m/%Y')}")
        print(f"   Dernière date: {dates_disponibles[0].strftime('%d/%m/%Y')}\n")

        print("🔟 Dates les plus récentes:")
        for i, date in enumerate(dates_disponibles[:10], 1):
            nb_ventes = len(df[df['Date facture/avoir'] == date])
            montant = df[df['Date facture/avoir'] == date]['Montant vente (réel)'].sum()
            print(f"   {i:2d}. {date.strftime('%d/%m/%Y')} - {nb_ventes:3d} ventes - {format_currency(montant)}")

        print("\n" + "="*80)
        print("\n💡 Options:")
        print("   1. ENTRÉE = dernière date")
        print("   2. Entrer une date JJ/MM/AAAA")
        print("   3. Entrer un numéro 1 à 10\n")

        choix = input("Votre choix: ").strip()

        if not choix:
            date_choisie = dates_disponibles[0]
            print(f"\n✅ Date sélectionnée: {date_choisie.strftime('%d/%m/%Y')} (dernière date)")
            return date_choisie

        if choix.isdigit() and 1 <= int(choix) <= min(10, len(dates_disponibles)):
            date_choisie = dates_disponibles[int(choix) - 1]
            print(f"\n✅ Date sélectionnée: {date_choisie.strftime('%d/%m/%Y')}")
            return date_choisie

        try:
            date_choisie = pd.to_datetime(choix, format='%d/%m/%Y')
            if date_choisie in dates_disponibles:
                print(f"\n✅ Date sélectionnée: {date_choisie.strftime('%d/%m/%Y')}")
                return date_choisie
            else:
                print(f"\n⚠️  La date {choix} n'existe pas dans le fichier.")
                date_choisie = dates_disponibles[0]
                print(f"✅ Date sélectionnée: {date_choisie.strftime('%d/%m/%Y')}")
                return date_choisie
        except:
            print(f"\n❌ Format de date invalide. Utilisation de la dernière date...")
            date_choisie = dates_disponibles[0]
            print(f"✅ Date sélectionnée: {date_choisie.strftime('%d/%m/%Y')}")
            return date_choisie

    except Exception as e:
        print(f"❌ Erreur lors de la sélection de date: {e}")
        return df['Date facture/avoir'].max()

# ===== ANALYSE DES MARQUES =====

def analyse_marques(df, date_selectionnee):
    """Analyse les ventes par marque pour la date sélectionnée"""
    print_section("🏷️  ANALYSE DES VENTES PAR MARQUE", "=")
    try:
        date_str = date_selectionnee.strftime('%d/%m/%Y')

        ventes_date = df[df['Date facture/avoir'] == date_selectionnee].copy()
        ventes_cumul = df[df['Date facture/avoir'] <= date_selectionnee]

        marques_date = ventes_date.groupby('Marque_Regroupee')['Montant vente (réel)'].sum()
        marques_cumul = ventes_cumul.groupby('Marque_Regroupee')['Montant vente (réel)'].sum()

        rapport_marques = []

        print(f"📅 Date analysée: {date_str}")
        print(f"🎯 Trimestre: {TRIMESTRE_ACTUEL}\n")

        print(f"{'Marque':<25} {'Ventes ' + date_str:<20} {'Cumul Total':<20} {'Target':<20} {'Réalisation':<15} {'Statut':<10}")
        print("=" * 120)

        for marque_original, target in TARGETS_MARQUES.items():
            marque = marque_original.upper()
            vente_jour = marques_date.get(marque, 0)
            vente_cumul = marques_cumul.get(marque, 0)
            pourcentage = (vente_cumul / target * 100) if target > 0 else 0
            emoji = get_performance_emoji(pourcentage)

            print(f"{marque_original:<25} {format_currency(vente_jour):<20} {format_currency(vente_cumul):<20} {format_currency(target):<20} {pourcentage:>6.2f}%      {emoji}")

            rapport_marques.append({
                'Marque': marque_original,
                f'Ventes du {date_str} (MAD)': vente_jour,
                'Cumul Total (MAD)': vente_cumul,
                'Target Trimestrielle (MAD)': target,
                'Réalisation (%)': pourcentage,
                'Écart (MAD)': vente_cumul - target,
                'Statut': emoji
            })

        print("=" * 120)

        total_ventes_jour = sum(r[f'Ventes du {date_str} (MAD)'] for r in rapport_marques)
        total_cumul = sum(r['Cumul Total (MAD)'] for r in rapport_marques)
        total_targets = sum(TARGETS_MARQUES.values())
        pourcentage_global = (total_cumul / total_targets * 100) if total_targets > 0 else 0

        print(f"\n{'TOTAL':<25} {format_currency(total_ventes_jour):<20} {format_currency(total_cumul):<20} {format_currency(total_targets):<20} {pourcentage_global:>6.2f}%\n")

        df_rapport_marques = pd.DataFrame(rapport_marques).sort_values('Cumul Total (MAD)', ascending=False)

        # Synthèse marques pour onglet global
        synthese_marques = []
        for r in rapport_marques:
            synthese_marques.append({
                'Type': 'MARQUE',
                'Libellé': r['Marque'],
                f'CA du {date_str} (MAD)': r[f'Ventes du {date_str} (MAD)'],
                f'CA au {date_str} (MAD)': r['Cumul Total (MAD)'],
                f'TARGET {TRIMESTRE_ACTUEL} (MAD)': r['Target Trimestrielle (MAD)'],
                'Réalisation (%)': r['Réalisation (%)'],
                'Écart (MAD)': r['Écart (MAD)'],
                'Statut': r['Statut']
            })

        df_synthese_marques = pd.DataFrame(synthese_marques).sort_values(f'CA au {date_str} (MAD)', ascending=False)

        return df_rapport_marques, total_ventes_jour, total_cumul, total_targets, df_synthese_marques

    except Exception as e:
        print(f"❌ Erreur lors de l'analyse des marques: {e}")
        import traceback
        traceback.print_exc()
        return None, 0, 0, 0, None

# ===== ANALYSE DES VENDEURS =====

def analyse_vendeur(df, vendeur, date_selectionnee):
    """Analyse détaillée pour un vendeur à une date donnée"""
    try:
        groupe = df[df['Code vendeur'] == vendeur].copy()
        ventes_date_selectionnee = groupe[groupe['Date facture/avoir'] == date_selectionnee]

        total_general = groupe['Montant vente (réel)'].sum()
        nb_ventes = len(groupe)
        premiere_date = groupe['Date facture/avoir'].min()

        target = TARGETS_VENDEURS.get(vendeur)
        pourcentage = (total_general / target * 100) if target else None

        return {
            'vendeur': vendeur,
            'ventes_date_selectionnee': ventes_date_selectionnee,
            'total_date_selectionnee': ventes_date_selectionnee['Montant vente (réel)'].sum(),
            'total_general': total_general,
            'nb_ventes': nb_ventes,
            'premiere_date': premiere_date,
            'target': target,
            'pourcentage': pourcentage,
            'groupe': groupe
        }
    except Exception as e:
        print(f"⚠️  Erreur analyse vendeur {vendeur}: {e}")
        return None

# ===== VISUALISATIONS =====

def create_visualizations(df, date_selectionnee, df_marques):
    """Crée des visualisations pour le rapport avec gestion d'erreurs"""
    print_section("📊 GÉNÉRATION DES GRAPHIQUES", "-")
    try:
        fig = plt.figure(figsize=(20, 12))
        date_str = date_selectionnee.strftime('%d/%m/%Y')
        fig.suptitle(f'TABLEAU DE BORD DES VENTES - Date: {date_str}', fontsize=22, fontweight='bold', y=0.98)

        gs = fig.add_gridspec(3, 2, hspace=0.3, wspace=0.25)

        ax1 = fig.add_subplot(gs[0, 0])
        ventes_par_vendeur = df.groupby('Code vendeur')['Montant vente (réel)'].sum().sort_values(ascending=False)
        colors = sns.color_palette("husl", len(ventes_par_vendeur))
        ventes_par_vendeur.plot(kind='bar', ax=ax1, color=colors)
        ax1.set_title('Total des Ventes par Vendeur (Cumul)', fontsize=14, fontweight='bold')
        ax1.set_xlabel('Vendeur', fontsize=11)
        ax1.set_ylabel('Montant (MAD)', fontsize=11)
        ax1.tick_params(axis='x', rotation=45)
        ax1.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x/1e6:.1f}M'))

        ax2 = fig.add_subplot(gs[0, 1])
        vendeurs_avec_target = [v for v in ventes_par_vendeur.index if v in TARGETS_VENDEURS]
        if vendeurs_avec_target:
            x = np.arange(len(vendeurs_avec_target))
            width = 0.35
            realisations = [ventes_par_vendeur[v] for v in vendeurs_avec_target]
            targets = [TARGETS_VENDEURS[v] for v in vendeurs_avec_target]
            ax2.bar(x - width/2, realisations, width, label='Réalisé', color='#2ecc71')
            ax2.bar(x + width/2, targets, width, label='Target', color='#e74c3c', alpha=0.7)
            ax2.set_title(f'Vendeurs: Réalisation vs Target ({TRIMESTRE_ACTUEL})', fontsize=14, fontweight='bold')
            ax2.set_xlabel('Vendeur', fontsize=11)
            ax2.set_ylabel('Montant (MAD)', fontsize=11)
            ax2.set_xticks(x)
            ax2.set_xticklabels(vendeurs_avec_target, rotation=45, ha='right')
            ax2.legend()
            ax2.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x/1e6:.1f}M'))

        ax3 = fig.add_subplot(gs[1, 0])
        top_marques = df.groupby('Marque_Regroupee')['Montant vente (réel)'].sum().nlargest(10).sort_values(ascending=True)
        colors_marques = sns.color_palette("coolwarm", len(top_marques))
        top_marques.plot(kind='barh', ax=ax3, color=colors_marques)
        ax3.set_title('Top 10 Marques (Cumul Total)', fontsize=14, fontweight='bold')
        ax3.set_xlabel('Montant (MAD)', fontsize=11)
        ax3.set_ylabel('Marque', fontsize=11)
        ax3.xaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x/1e6:.1f}M'))

        ax4 = fig.add_subplot(gs[1, 1])
        marques_cumul = df.groupby('Marque_Regroupee')['Montant vente (réel)'].sum()
        targets_normalized = {k.upper(): v for k, v in TARGETS_MARQUES.items()}
        marques_avec_target = [m for m in marques_cumul.index if m.upper() in targets_normalized][:10]
        if marques_avec_target:
            x = np.arange(len(marques_avec_target))
            width = 0.35
            realisations_m = [marques_cumul[m] for m in marques_avec_target]
            targets_m = [targets_normalized[m.upper()] for m in marques_avec_target]
            ax4.bar(x - width/2, realisations_m, width, label='Réalisé', color='#3498db')
            ax4.bar(x + width/2, targets_m, width, label='Target', color='#e67e22', alpha=0.7)
            ax4.set_title(f'Marques: Réalisation vs Target ({TRIMESTRE_ACTUEL})', fontsize=14, fontweight='bold')
            ax4.set_xlabel('Marque', fontsize=11)
            ax4.set_ylabel('Montant (MAD)', fontsize=11)
            ax4.set_xticks(x)
            ax4.set_xticklabels(marques_avec_target, rotation=45, ha='right', fontsize=9)
            ax4.legend()
            ax4.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x/1e6:.1f}M'))

        ax5 = fig.add_subplot(gs[2, 0])
        ventes_date = df[df['Date facture/avoir'] == date_selectionnee]
        if not ventes_date.empty:
            ventes_par_vendeur_date = ventes_date.groupby('Code vendeur')['Montant vente (réel)'].sum().sort_values(ascending=True)
            ventes_par_vendeur_date.plot(kind='barh', ax=ax5, color=sns.color_palette("viridis", len(ventes_par_vendeur_date)))
            ax5.set_title(f'Ventes du {date_str} par Vendeur', fontsize=14, fontweight='bold')
            ax5.set_xlabel('Montant (MAD)', fontsize=11)
            ax5.set_ylabel('Vendeur', fontsize=11)
            ax5.xaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x/1e3:.0f}K'))

        ax6 = fig.add_subplot(gs[2, 1])
        if not ventes_date.empty:
            ventes_marques_date = ventes_date.groupby('Marque_Regroupee')['Montant vente (réel)'].sum().nlargest(10).sort_values(ascending=True)
            colors_date = sns.color_palette("plasma", len(ventes_marques_date))
            ventes_marques_date.plot(kind='barh', ax=ax6, color=colors_date)
            ax6.set_title(f'Top 10 Marques du {date_str}', fontsize=14, fontweight='bold')
            ax6.set_xlabel('Montant (MAD)', fontsize=11)
            ax6.set_ylabel('Marque', fontsize=11)
            ax6.xaxis.set_major_formatter(plt.FuncFormatter(lambda x, p: f'{x/1e3:.0f}K'))

        plt.savefig('dashboard_ventes.png', dpi=300, bbox_inches='tight')
        print("✅ Graphiques sauvegardés: dashboard_ventes.png")
        plt.show()
        return True

    except Exception as e:
        print(f"❌ Erreur lors de la création des graphiques: {e}")
        import traceback
        traceback.print_exc()
        return False

# ===== RAPPORT VENDEURS =====

def generate_report(df, date_selectionnee):
    """Génère le rapport complet pour une date donnée"""
    try:
        date_str = date_selectionnee.strftime('%d/%m/%Y')

        print_section(f"🎯 RAPPORT DES VENTES PAR VENDEUR - {date_str}", "=")

        premiere_date = df['Date facture/avoir'].min()
        premiere_date_str = premiere_date.strftime('%d/%m/%Y')
        derniere_date_str = df['Date facture/avoir'].max().strftime('%d/%m/%Y')

        print(f"📅 Période totale: {premiere_date_str} → {derniere_date_str}")
        print(f"🎯 Date analysée: {date_str}")
        print(f"🏆 Trimestre: {TRIMESTRE_ACTUEL}\n")

        rapport_lignes = []
        analyses = []

        ventes_date = df[df['Date facture/avoir'] == date_selectionnee]
        total_date_global = ventes_date['Montant vente (réel)'].sum()
        nb_ventes_date = len(ventes_date)

        print_section(f"📊 RÉSUMÉ DE LA DATE: {date_str}", "-")
        print(f"💰 Total des ventes du jour: {format_currency(total_date_global)}")
        print(f"📈 Nombre de ventes: {nb_ventes_date}")
        if nb_ventes_date > 0:
            print(f"🧮 Vente moyenne: {format_currency(total_date_global / nb_ventes_date)}")

        for vendeur in sorted(df['Code vendeur'].unique()):
            print_section(f"👤 VENDEUR: {vendeur}", "-")

            analyse = analyse_vendeur(df, vendeur, date_selectionnee)
            if not analyse:
                continue
            analyses.append(analyse)

            # CAS SPÉCIAL BOUCHRA
            if vendeur == "BOUCHRA":
                total_jour = analyse['total_date_selectionnee']

                print(f"  {'CA du ' + date_str:<50} {format_currency(total_jour):>20}")
                print(f"  {'-' * 72}")

                print(f"\n  {'*' * 72}")
                print(f"  📊 CA au {date_str}")
                print(f"  {'*' * 72}")
                print(f"  💰 Montant total: {format_currency(analyse['total_general'])}")

                if analyse['target']:
                    emoji = get_performance_emoji(analyse['pourcentage'])
                    print(f"\n  🎯 TARGET {TRIMESTRE_ACTUEL}")
                    print(f"  {emoji} RÉALISATION: {analyse['pourcentage']:.2f}%")

                rapport_lignes.append({
                    'Code Vendeur': vendeur,
                    'Date': '',
                    'Nom Client': '',
                    'Montant Vente': ''
                })
                rapport_lignes.append({
                    'Code Vendeur': '',
                    'Date': date_str,
                    'Nom Client': f'CA du {date_str}',
                    'Montant Vente': total_jour
                })
                rapport_lignes.append({
                    'Code Vendeur': '',
                    'Date': '',
                    'Nom Client': f'CA au {date_str}',
                    'Montant Vente': analyse['total_general']
                })
                if analyse['target']:
                    rapport_lignes.append({
                        'Code Vendeur': '',
                        'Date': '',
                        'Nom Client': f'TARGET {TRIMESTRE_ACTUEL}',
                        'Montant Vente': analyse['target']
                    })
                    rapport_lignes.append({
                        'Code Vendeur': '',
                        'Date': '',
                        'Nom Client': 'RÉALISATION (%)',
                        'Montant Vente': analyse['pourcentage']
                    })

                print(f"  {'*' * 72}\n")
                continue

            # LOGIQUE NORMALE POUR LES AUTRES VENDEURS
            rapport_lignes.append({
                'Code Vendeur': vendeur,
                'Date': '',
                'Nom Client': '',
                'Montant Vente': ''
            })

            if not analyse['ventes_date_selectionnee'].empty:
                print(f"📅 Facturation du {date_str}:")

                rapport_lignes.append({
                    'Code Vendeur': '',
                    'Date': f'FACTURATION DU {date_str}',
                    'Nom Client': '',
                    'Montant Vente': ''
                })

                ventes_par_client = analyse['ventes_date_selectionnee'].groupby('Nom client')['Montant vente (réel)'].sum().sort_values(ascending=False)

                print(f"\n  {'Nom Client':<50} {'Montant':>20}")
                print(f"  {'-' * 72}")

                for client, montant in ventes_par_client.items():
                    print(f"  {client:<50} {format_currency(montant):>20}")
                    rapport_lignes.append({
                        'Code Vendeur': '',
                        'Date': '',
                        'Nom Client': client,
                        'Montant Vente': montant
                    })

                print(f"  {'─' * 72}")
                print(f"  {'CA du ' + date_str:<50} {format_currency(analyse['total_date_selectionnee']):>20}")
                print(f"  {'─' * 72}")
                print(f"  📊 Nombre de clients: {len(ventes_par_client)}")
                print(f"  🧮 Montant moyen par client: {format_currency(analyse['total_date_selectionnee'] / len(ventes_par_client))}")

                rapport_lignes.append({
                    'Code Vendeur': '',
                    'Date': '',
                    'Nom Client': f'CA du {date_str}',
                    'Montant Vente': analyse['total_date_selectionnee']
                })
            else:
                print(f"⚠️  Aucune vente le {date_str}")
                rapport_lignes.append({
                    'Code Vendeur': '',
                    'Date': f'FACTURATION DU {date_str}',
                    'Nom Client': 'Pas de ventes',
                    'Montant Vente': 0
                })

            print(f"\n  {'*' * 72}")
            print(f"  📊 CA au {date_str}")
            print(f"  {'*' * 72}")
            print(f"  💰 Montant total: {format_currency(analyse['total_general'])}")
            print(f"  📈 Nombre de ventes: {analyse['nb_ventes']}")
            if analyse['nb_ventes'] > 0:
                print(f"  🧮 Vente moyenne: {format_currency(analyse['total_general'] / analyse['nb_ventes'])}")

            rapport_lignes.append({
                'Code Vendeur': '',
                'Date': '',
                'Nom Client': f'CA au {date_str}',
                'Montant Vente': analyse['total_general']
            })

            if analyse['target']:
                emoji = get_performance_emoji(analyse['pourcentage'])
                print(f"\n  🎯 TARGET {TRIMESTRE_ACTUEL}")
                print(f"  {emoji} RÉALISATION: {analyse['pourcentage']:.2f}%")

                ecart = analyse['total_general'] - analyse['target']
                if ecart >= 0:
                    print(f"  ✅ Dépassement: {format_currency(ecart)}")
                else:
                    print(f"  ⚠️  Reste à réaliser: {format_currency(abs(ecart))}")

                rapport_lignes.extend([
                    {
                        'Code Vendeur': '',
                        'Date': '',
                        'Nom Client': f'TARGET {TRIMESTRE_ACTUEL}',
                        'Montant Vente': analyse['target']
                    },
                    {
                        'Code Vendeur': '',
                        'Date': '',
                        'Nom Client': 'RÉALISATION (%)',
                        'Montant Vente': analyse['pourcentage']
                    }
                ])

            print(f"  {'*' * 72}\n")

                # ===== INSERTION DU RÉCAP GLOBAL AU DÉBUT DU RAPPORT =====
        total_ca_jour = sum(a['total_date_selectionnee'] for a in analyses if a)
        # FIX: Calculer directement depuis le DataFrame
        total_ca_cumul = df[df['Date facture/avoir'] <= date_selectionnee]['Montant vente (réel)'].sum()
        total_targets = sum(TARGETS_VENDEURS.values())
        realisation = (total_ca_cumul / total_targets * 100) if total_targets > 0 else 0
        
        recap_global = [
            {
                'Code Vendeur': 'RÉCAPITULATIF GLOBAL',
                'Date': '',
                'Nom Client': '',
                'Montant Vente': ''
            },
            {
                'Code Vendeur': '',
                'Date': '',
                'Nom Client': '',
                'Montant Vente': ''
            },
            {
                'Code Vendeur': '',
                'Date': date_str,
                'Nom Client': f'CA du {date_str}',
                'Montant Vente': total_ca_jour
            },
            {
                'Code Vendeur': '',
                'Date': date_str,
                'Nom Client': f'CA au {date_str}',
                'Montant Vente': total_ca_cumul
            },
            {
                'Code Vendeur': '',
                'Date': '',
                'Nom Client': 'TARGET Q4 2024',
                'Montant Vente': total_targets
            },
            {
                'Code Vendeur': '',
                'Date': '',
                'Nom Client': 'RÉALISATION (%)',
                'Montant Vente': realisation
            },
            {
                'Code Vendeur': '',
                'Date': '',
                'Nom Client': '',
                'Montant Vente': ''
            },
            {
                'Code Vendeur': '═══════════════════',
                'Date': '',
                'Nom Client': '',
                'Montant Vente': ''
            },
            {
                'Code Vendeur': '',
                'Date': '',
                'Nom Client': '',
                'Montant Vente': ''
            }
        ]
        
        rapport_lignes = recap_global + rapport_lignes
        df_rapport = pd.DataFrame(rapport_lignes)


        print_section("📈 RÉSUMÉ GLOBAL", "=")
        total_vendeurs = sum(a['total_general'] for a in analyses if a)
        total_targets_vendeurs = sum(TARGETS_VENDEURS.values())
        realisation_globale = (total_vendeurs / total_targets_vendeurs * 100) if total_targets_vendeurs > 0 else 0

        print(f"💰 Total des ventes (tous vendeurs): {format_currency(total_vendeurs)}")
        print(f"🎯 Total des targets: {format_currency(total_targets_vendeurs)}")
        print(f"📊 Réalisation globale: {realisation_globale:.2f}% {get_performance_emoji(realisation_globale)}")
        print(f"💵 Écart: {format_currency(total_vendeurs - total_targets_vendeurs)}")

        # ===== RÉCAPITULATIF GLOBAL TOUS VENDEURS =====
        print_section("📊 RÉCAPITULATIF GLOBAL - TOUS LES VENDEURS", "=")
        
        total_ca_jour = sum(a['total_date_selectionnee'] for a in analyses if a)
        
        print(f"\n{'Indicateur':<40} {'Montant':>20}")
        print("=" * 62)
        print(f"{'CA du ' + date_str:<40} {format_currency(total_ca_jour):>20}")
        print(f"{'CA au ' + date_str:<40} {format_currency(total_vendeurs):>20}")
        print(f"{'TARGET Q4 2024':<40} {format_currency(total_targets_vendeurs):>20}")
        print("-" * 62)
        emoji = get_performance_emoji(realisation_globale)
        print(f"{'RÉALISATION':<40} {realisation_globale:>18.2f}% {emoji}")
        print("=" * 62)


        # Synthèse vendeurs pour onglet global
        synthese_vendeurs = []
        for analyse in analyses:
            if not analyse:
                continue
            vendeur = analyse['vendeur']
            ca_jour = analyse['total_date_selectionnee']
            ca_cumul = analyse['total_general']
            target = analyse['target'] if analyse['target'] else 0
            real = (ca_cumul / target * 100) if target else 0
            ecart = ca_cumul - target
            emoji = get_performance_emoji(real)

            synthese_vendeurs.append({
                'Type': 'VENDEUR',
                'Libellé': vendeur,
                f'CA du {date_str} (MAD)': ca_jour,
                f'CA au {date_str} (MAD)': ca_cumul,
                f'TARGET {TRIMESTRE_ACTUEL} (MAD)': target,
                'Réalisation (%)': real,
                'Écart (MAD)': ecart,
                'Statut': emoji
            })

        df_synthese_vendeurs = pd.DataFrame(synthese_vendeurs).sort_values(f'CA au {date_str} (MAD)', ascending=False)

        return df_rapport, analyses, df_synthese_vendeurs

    except Exception as e:
        print(f"❌ Erreur lors de la génération du rapport: {e}")
        import traceback
        traceback.print_exc()
        return None, None, None

# ===== EXPORT EXCEL =====

def export_to_excel(df_rapport, df_marques, df_synthese_global, date_selectionnee):
    """Exporte les rapports vers Excel avec formatage coloré"""
    print_section("💾 EXPORT EXCEL", "-")
    try:
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter
        
        date_str = date_selectionnee.strftime('%Y%m%d')
        filename = f'rapport_ventes_{date_str}.xlsx'
        
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            df_rapport.to_excel(writer, sheet_name='Rapport Vendeurs', index=False)
            df_marques.to_excel(writer, sheet_name='Détail Marques', index=False)
            df_synthese_global.to_excel(writer, sheet_name='Synthèse Marques & Vendeurs', index=False)
            
            # ===== FORMATAGE RAPPORT VENDEURS =====
            workbook = writer.book
            ws_rapport = writer.sheets['Rapport Vendeurs']
            
            # Styles
            header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            header_font = Font(bold=True, color="FFFFFF", size=12)
            
            # Style pour RÉCAP GLOBAL
            recap_title_fill = PatternFill(start_color="0070C0", end_color="0070C0", fill_type="solid")
            recap_title_font = Font(bold=True, color="FFFFFF", size=14)
            
            recap_fill = PatternFill(start_color="E7F3FF", end_color="E7F3FF", fill_type="solid")
            recap_font = Font(bold=True, size=11, color="1F4E78")
            
            realisation_fill = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")
            realisation_font = Font(bold=True, color="FFFFFF", size=12)
            
            section_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            section_font = Font(bold=True, color="FFFFFF", size=11)
            
            total_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")
            total_font = Font(bold=True, color="FFFFFF", size=11)
            
            even_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
            odd_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            
            thin_border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            
            thick_border = Border(
                left=Side(style='thick', color='1F4E78'),
                right=Side(style='thick', color='1F4E78'),
                top=Side(style='thick', color='1F4E78'),
                bottom=Side(style='thick', color='1F4E78')
            )
            
            center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
            left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
            right_align = Alignment(horizontal='right', vertical='center')
            
            # En-têtes
            for col_num, col_title in enumerate(df_rapport.columns, 1):
                cell = ws_rapport.cell(row=1, column=col_num)
                cell.value = col_title
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center_align
                cell.border = thin_border
            
            # Largeur des colonnes
            ws_rapport.column_dimensions['A'].width = 25
            ws_rapport.column_dimensions['B'].width = 15
            ws_rapport.column_dimensions['C'].width = 45
            ws_rapport.column_dimensions['D'].width = 20
            
            # Formatage des données
            for row_num, row_data in enumerate(df_rapport.values, 2):
                for col_num, value in enumerate(row_data, 1):
                    cell = ws_rapport.cell(row=row_num, column=col_num)
                    cell.value = value
                    cell.border = thin_border
                    
                    col_a_value = str(row_data[0]) if len(row_data) > 0 else ""
                    col_c_value = str(row_data[2]) if len(row_data) > 2 else ""
                    
                    # ===== RÉCAP GLOBAL (titre) =====
                    if "RÉCAPITULATIF GLOBAL" in col_a_value:
                        cell.fill = recap_title_fill
                        cell.font = recap_title_font
                        cell.alignment = center_align
                        cell.border = thick_border
                        if col_num == 1:
                            ws_rapport.merge_cells(f'A{row_num}:D{row_num}')
                    
                    # ===== RÉCAP GLOBAL (lignes de données) =====
                    elif any(x in col_c_value for x in ["CA du", "CA au", "TARGET Q4"]):
                        cell.fill = recap_fill
                        cell.font = recap_font
                        cell.border = thick_border
                        if col_num == 4:
                            cell.alignment = right_align
                            cell.number_format = '#,##0.00'
                        else:
                            cell.alignment = left_align
                    
                    # ===== RÉALISATION =====
                    elif "RÉALISATION" in col_c_value:
                        cell.fill = realisation_fill
                        cell.font = realisation_font
                        cell.border = thick_border
                        if col_num == 4:
                            cell.alignment = right_align
                            cell.number_format = '0.00"%"'
                        else:
                            cell.alignment = left_align
                    
                    # ===== Ligne de séparation =====
                    elif "═══" in col_a_value:
                        cell.value = ""
                        cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                        cell.border = Border(
                            bottom=Side(style='thick', color='1F4E78')
                        )
                    
                    # ===== Sections vendeurs =====
                    elif not col_c_value or col_c_value.strip() == "":
                        if col_a_value and col_a_value.strip() and "═══" not in col_a_value:
                            cell.fill = section_fill
                            cell.font = section_font
                            cell.alignment = left_align
                    
                    # ===== Totaux =====
                    elif any(x in col_c_value for x in ["TOTAL", "CUMUL"]) or (col_c_value.startswith("TARGET") and "Q4" not in col_c_value):
                        cell.fill = total_fill
                        cell.font = total_font
                        if col_num == 4:
                            cell.alignment = right_align
                            if "RÉALISATION" in col_c_value:
                                cell.number_format = '0.00"%"'
                            else:
                                cell.number_format = '#,##0.00'
                        else:
                            cell.alignment = left_align
                    
                    # ===== Lignes normales =====
                    else:
                        cell.fill = even_fill if row_num % 2 == 0 else odd_fill
                        cell.font = Font(size=10)
                        if col_num == 4:
                            cell.alignment = right_align
                            if isinstance(value, (int, float)):
                                cell.number_format = '#,##0.00'
                        else:
                            cell.alignment = left_align
            
            ws_rapport.freeze_panes = "A2"
            
            # ===== FORMATAGE DÉTAIL MARQUES =====
            ws_marques = writer.sheets['Détail Marques']
            for col_num, col_title in enumerate(df_marques.columns, 1):
                cell = ws_marques.cell(row=1, column=col_num)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center_align
                cell.border = thin_border
            
            for row_num in range(2, ws_marques.max_row + 1):
                for col_num in range(1, ws_marques.max_column + 1):
                    cell = ws_marques.cell(row=row_num, column=col_num)
                    cell.fill = even_fill if row_num % 2 == 0 else odd_fill
                    cell.border = thin_border
                    if col_num >= 2:
                        cell.number_format = '#,##0.00'
                        cell.alignment = right_align
                    else:
                        cell.alignment = left_align
            
            ws_marques.column_dimensions['A'].width = 25
            for col_num in range(2, ws_marques.max_column + 1):
                ws_marques.column_dimensions[get_column_letter(col_num)].width = 18
            ws_marques.freeze_panes = "A2"
            
            # ===== FORMATAGE SYNTHÈSE GLOBAL =====
            ws_synthese = writer.sheets['Synthèse Marques & Vendeurs']
            for col_num, col_title in enumerate(df_synthese_global.columns, 1):
                cell = ws_synthese.cell(row=1, column=col_num)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center_align
                cell.border = thin_border
            
            for row_num in range(2, ws_synthese.max_row + 1):
                cell_type = ws_synthese.cell(row=row_num, column=1).value
                if cell_type == "MARQUE":
                    row_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
                elif cell_type == "VENDEUR":
                    row_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
                else:
                    row_fill = even_fill if row_num % 2 == 0 else odd_fill
                
                for col_num in range(1, ws_synthese.max_column + 1):
                    cell = ws_synthese.cell(row=row_num, column=col_num)
                    cell.fill = row_fill
                    cell.border = thin_border
                    if col_num >= 3:
                        cell.number_format = '#,##0.00'
                        cell.alignment = right_align
                    else:
                        cell.alignment = left_align
            
            ws_synthese.column_dimensions['A'].width = 12
            ws_synthese.column_dimensions['B'].width = 25
            for col_num in range(3, ws_synthese.max_column + 1):
                ws_synthese.column_dimensions[get_column_letter(col_num)].width = 18
            ws_synthese.freeze_panes = "A2"
        
        print(f"✅ Rapport exporté: {filename}")
        if IN_COLAB:
            files.download(filename)
            print("📥 Téléchargement automatique lancé")
        return filename
    except Exception as e:
        print(f"❌ Erreur lors de l'export: {e}")
        import traceback
        traceback.print_exc()
        return None


# ===== FONCTION PRINCIPALE =====

def main():
    """Fonction principale orchestrant l'ensemble du processus"""
    print_section("🚀 SYSTÈME D'ANALYSE DES VENTES", "=")
    print("Version Optimisée Google Colab")
    print(f"Trimestre: {TRIMESTRE_ACTUEL}\n")
    try:
        filename = upload_file()
        if not filename:
            print("❌ Impossible de continuer sans fichier")
            return

        df = load_and_clean_data(filename)
        if df is None:
            print("❌ Impossible de continuer sans données valides")
            return

        date_selectionnee = select_date(df)
        
        # DEBUG : Vérification des montants
        debug_montants(df, date_selectionnee)

        df_marques, total_jour_marques, total_cumul_marques, total_targets_marques, df_synthese_marques = \
            analyse_marques(df, date_selectionnee)

        df_rapport, analyses, df_synthese_vendeurs = generate_report(df, date_selectionnee)

        # Fusion des deux synthèses
        df_synthese_global = pd.concat([df_synthese_marques, df_synthese_vendeurs], ignore_index=True)

        create_visualizations(df, date_selectionnee, df_marques)

        if df_rapport is not None and df_marques is not None:
            export_to_excel(df_rapport, df_marques, df_synthese_global, date_selectionnee)

        print_section("✅ ANALYSE TERMINÉE AVEC SUCCÈS", "=")
        print("📊 Tous les rapports ont été générés")
        print("📈 Les graphiques ont été créés")
        print("💾 Les fichiers sont prêts à être téléchargés")

    except KeyboardInterrupt:
        print("\n\n⚠️  Processus interrompu par l'utilisateur")
    except Exception as e:
        print(f"\n\n❌ Erreur critique: {e}")
        import traceback
        traceback.print_exc()

# ===== EXÉCUTION =====

if __name__ == "__main__":
    main()
