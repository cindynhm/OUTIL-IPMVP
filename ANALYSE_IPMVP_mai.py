import pandas as pd
import numpy as np
import scipy.stats as stats
import statsmodels.api as sm
import math
import matplotlib.pyplot as plt
import os
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

pd.set_option('display.max_columns', None)
pd.set_option('display.width', 1000)

def nettoyer_nom_excel(s):
    return "".join(c for c in str(s).upper() if c.isalnum() or c in " _-")[:15].strip()

PRESENCE_CHAUFFAGE_ELECTRIQUE = False

try:
    df_meteo_daily = pd.read_csv("meteo_officielle_complete.csv", sep=";", decimal=",")
    df_meteo_daily["Date"] = pd.to_datetime(df_meteo_daily["Date"], format="%d/%m/%Y")
except Exception as e:
    print(" Erreur : base météo journalière manquante.", e)
    df_meteo_daily = pd.DataFrame(columns=["Date", "DJU_18", "Soleil_Wh_m2", "Vent_kmh"])

try:
    df_cal_daily = pd.read_csv("3_calendrier_ouverture_continu.csv", sep=";")
    df_cal_daily["Date"] = pd.to_datetime(df_cal_daily["Date"], format="%Y-%m-%d")
except Exception as e:
    print(" Erreur : base calendrier journalière manquante.", e)
    df_cal_daily = pd.DataFrame(columns=["Date", "Est_Jour_Ecole"])

if not df_meteo_daily.empty and not df_cal_daily.empty:
    df_daily = pd.merge(df_cal_daily, df_meteo_daily, on="Date", how="inner")
else:
    raise ValueError("Bases de données journalières introuvables.")

fichier_excel = "CPE 9 Consommations v2.xlsx"
print(f"\nScript exécuté : {os.path.abspath(__file__)}")
print(f"       Dossier de travail : {os.getcwd()}")
print(f"       Classeur source : {os.path.abspath(fichier_excel)}")

try:
    xl = pd.ExcelFile(fichier_excel)
    noms_batiments = xl.sheet_names
    
    print(" BÂTIMENTS DÉTECTÉS :")
    for i, nom in enumerate(noms_batiments):
        print(f"  {i+1} - {nom}")
    
    choix = input("\nNuméro du bâtiment à analyser : ")
    
    try:
        idx = int(choix.strip()) - 1
        if idx < 0 or idx >= len(noms_batiments):
            print(" Saisie hors liste. Sélection par défaut : 1er bâtiment.")
            idx = 0
    except ValueError:
        print(" Saisie non valide. Sélection par défaut : 1er bâtiment.")
        idx = 0
        
    onglet_cible = noms_batiments[idx]
    nom_fich_clean = nettoyer_nom_excel(onglet_cible)
    fichier_export = f"Analyse_IPMVP_{nom_fich_clean}.xlsx"

    if os.path.exists(fichier_export):
        try:
            os.remove(fichier_export)
            print(f"Ancien fichier '{fichier_export}' supprimé.")
        except:
            print(f"Impossible de supprimer '{fichier_export}'. Il est peut-être ouvert.")

    print(f" Lancement de l'analyse : {onglet_cible}")
    print(f"    Export : {fichier_export}")
    df_brut = pd.read_excel(fichier_excel, sheet_name=onglet_cible, header=None)
except Exception as e:
    print(f"Erreur d'accès à l'onglet : {e}")
    onglet_cible = "Site Défaut"
    fichier_export = "Analyse_IPMVP_Defaut.xlsx"
    df_brut = pd.read_excel(fichier_excel, header=None)

total_kwh_an = 1000000

def extract_energy_block(df, mot_cle):
    mot_cle = mot_cle.lower()
    for row_idx, row in df.iterrows():
        for col_idx, val in row.items():
            if isinstance(val, str) and mot_cle in val.lower():
                col_date = col_idx - 1 
                for c_idx, c_val in row.items():
                    if isinstance(c_val, str) and "date" in c_val.lower():
                        col_date = c_idx
                        break
                donnees = []
                for i in range(row_idx + 1, len(df)):
                    date_val = df.iat[i, col_date]
                    conso_val = df.iat[i, col_idx]
                    if pd.isna(date_val) and pd.isna(conso_val): break
                    if isinstance(date_val, str) and "date" in date_val.lower(): break
                    if not pd.isna(date_val):
                         donnees.append({"Date": date_val, val: conso_val})
                res_df = pd.DataFrame(donnees)
                return res_df, val
    return pd.DataFrame(), None

def analyser_energie(mot_cle_energie, df_brut, df_daily, nom_site="Site Inconnu", fichier_export="resultats.xlsx"):
    total_kwh_an = 1000000
    df_conso, energie_choisie = extract_energy_block(df_brut, mot_cle_energie)
    
    if df_conso.empty:
        raise ValueError(f"Impossible de trouver d'énergie avec le mot-clé '{mot_cle_energie}'")

    df_conso["Date"] = pd.to_datetime(df_conso["Date"], errors='coerce')
    df_conso = df_conso.dropna(subset=["Date"])
    
    dates = df_conso["Date"].tolist()
    for i in range(1, len(dates)):
        if dates[i] < dates[i-1] and (dates[i-1] - dates[i]).days > 300:
            print(f"       Ajustement : typo date corrigée (+1 an).")
            dates[i] = dates[i] + pd.DateOffset(years=1)
    df_conso["Date"] = dates

    df_conso = df_conso.sort_values("Date").reset_index(drop=True)
    df_conso[energie_choisie] = pd.to_numeric(df_conso[energie_choisie], errors='coerce')
    df_conso = df_conso.dropna(subset=[energie_choisie])

    dju_liste = []
    scol_liste = []
    hvac_liste = []
    hwe_liste = []
    occ_liste = []
    soleil_liste = []
    vent_liste = []
    mois_associe = []
    jours_totaux_liste = []
    date_str_liste = []
    date_fin_liste = []
    date_milieu_liste = []

    n_lignes = len(df_conso)
    for i in range(n_lignes):
        date_debut = df_conso.at[i, "Date"]
        if i < n_lignes - 1:
            date_fin = df_conso.at[i+1, "Date"]
        else:
            date_fin = date_debut + pd.DateOffset(months=1)
        
        date_milieu = date_debut + (date_fin - date_debut) / 2
        date_milieu_liste.append(date_milieu)
        
        masque = (df_daily["Date"] >= date_debut) & (df_daily["Date"] < date_fin)
        sous_df = df_daily[masque]
    
        if sous_df.empty:
            dju_liste.append(0)
            scol_liste.append(0)
            hvac_liste.append(0)
            hwe_liste.append(0)
            occ_liste.append(0)
            soleil_liste.append(0)
            vent_liste.append(0)
            jours_totaux_liste.append(0)
        else:
            dju_liste.append(sous_df["DJU_18"].sum())
            scol_liste.append(sous_df["Jours_Scolaires"].sum())
            hvac_liste.append(sous_df["Jours_Hors_Vacances"].sum())
            hwe_liste.append(sous_df["Jours_Hors_WeekEnd"].sum())
            occ_liste.append(sous_df["Poids_Occupation"].sum())
            soleil_liste.append(sous_df["Soleil_Wh_m2"].sum() if "Soleil_Wh_m2" in sous_df.columns else 0)
            vent_liste.append(sous_df["Vent_kmh"].mean() if "Vent_kmh" in sous_df.columns else 0)
            jours_totaux_liste.append(len(sous_df))
        
        mois_associe.append(int(date_debut.month))
        date_fin_display = date_fin - pd.Timedelta(days=1)
        date_fin_liste.append(date_fin_display)
        date_str_liste.append(date_fin_display.strftime("%d/%m/%y"))

    df_final = pd.DataFrame({
        "Date": date_milieu_liste,
        "Date_Fin": date_fin_liste,
        "Date_Str": date_str_liste,
        "Mois": mois_associe,
        "Jours_Totaux": jours_totaux_liste,
        "Jours_Scolaires": scol_liste,
        "Jours_Hors_Vac": hvac_liste,
        "Jours_Hors_WE": hwe_liste,
        "Indice_Occupation": occ_liste,
        "DJU": dju_liste,
        "Soleil": soleil_liste,
        "Vent": vent_liste,
        energie_choisie: df_conso[energie_choisie].values
    })
    
    total_kwh_an = df_final[energie_choisie].sum()
    total_jours_an = df_final["Jours_Totaux"].sum()
    print(f"\nDonnées chargées : {len(df_final)} mois.")
    print(f"     Conso totale période : {total_kwh_an:,.0f} kWh")
    print(f"     Durée totale : {total_jours_an} jours ({total_jours_an/365:.2f} an)")

    print(f" Synthèse des entrées : {energie_choisie.upper()}")
    df_print = df_final[["Date_Str", "Mois", "DJU", "Jours_Scolaires", "Jours_Hors_Vac", energie_choisie]].copy()
    df_print["DJU"] = df_print["DJU"].round(1)
    print(df_print.to_string(index=False))

    modeles_valides = []
    modeles_outlier = []

    def tester_modele(nom_test, df_test, colonnes_X, muet=False):
        """Réalise une régression OLS et retourne les stats complètes."""
        if len(df_test) < len(colonnes_X) + 2: return None
        
        if len(colonnes_X) > 1:
            corr_matrix = df_test[colonnes_X].corr().abs()
            upper = corr_matrix.where(np.triu(np.ones(corr_matrix.shape), k=1).astype(bool))
            if (upper > 0.8).any().any():
                if not muet: print(f"   [X] {nom_test} : Écarté : multicolinéarité (>0.8)")
                return None

        for col in colonnes_X:
            if df_test[col].sum() == 0:
                if not muet: print(f"   [X] {nom_test} : Variable {col} vide.")
                return None
            
        X = df_test[colonnes_X]
        X = sm.add_constant(X)
        y = df_test[energie_choisie]

        try:
            res_ols = sm.OLS(y, X).fit()
        except:
            return None
            
        Y_pred = res_ols.predict(X)
        Y_pred = np.maximum(0, Y_pred)
        
        n_c = len(y)
        k = len(colonnes_X) + 1
        
        if n_c <= k: return None

        rmse = math.sqrt(sum((y - Y_pred)**2) / (n_c - k))
        cvrmse = rmse / y.mean() if y.mean() > 0 else 0
        r_carre_aj = res_ols.rsquared_adj
        biais = (y.sum() - Y_pred.sum()) / y.sum()
        t_stats_ok = True
        for col in colonnes_X:
            if abs(res_ols.tvalues[col]) < 2.0: t_stats_ok = False
        df_deg = n_c - k
        t_val = stats.t.ppf(0.95, df_deg) if df_deg > 0 else 2.13
        df_12 = 12 - k
        t_12 = stats.t.ppf(0.95, df_12) if df_12 > 0 else t_val
        inc_mod_abs = rmse * math.sqrt(n_c) * math.sqrt(1 + 2/n_c) * t_val
        inc_12_abs = rmse * math.sqrt(12) * math.sqrt(1 + 2/n_c) * t_12

        if len(colonnes_X) == 1:
            col = colonnes_X[0]
            mean_x = df_test[col].mean()
            ss_x = ((df_test[col] - mean_x)**2).sum()
            marges = rmse * t_val * np.sqrt(1 + 1/n_c + ((df_test[col] - mean_x)**2) / ss_x)
        else:
            marges = pd.Series([rmse * t_val] * n_c, index=df_test.index)
        residus_abs = abs(y - Y_pred)
        nb_hors_tunnel = int((residus_abs > marges).sum())
        pire_idx = residus_abs.idxmax() if n_c > 0 else None

        t_stats_ok = True
        for col in colonnes_X:
            t_val_indiv = res_ols.tvalues[col]
            coef = res_ols.params[col]
            
            if abs(t_val_indiv) < 1.9:
                t_stats_ok = False
            
            if any(k in col for k in ["DJU", "Scol", "Vac", "WE", "Occup", "Vent"]):
                if coef < 0: t_stats_ok = False
            
            if "Soleil" in col and coef > 0: t_stats_ok = False

        if n_c <= 4:
            valide_ipmvp = (
                cvrmse < 0.30 and
                abs(biais) < 0.05 and
                nb_hors_tunnel == 0 and
                t_stats_ok
            )
        else:
            valide_ipmvp = (
                cvrmse < 0.20 and
                r_carre_aj > 0.80 and
                abs(biais) < 0.01 and
                t_stats_ok and
                nb_hors_tunnel == 0
            )

        res = {
            "nom": nom_test,
            "df_test": df_test.copy(),
            "colonnes_X": colonnes_X,
            "coeffs": res_ols.params,
            "rmse": rmse,
            "cvrmse": cvrmse,
            "r_carre_aj": r_carre_aj,
            "biais": biais,
            "stat_f": res_ols.fvalue,
            "inc_mod_abs": inc_mod_abs,
            "inc_12_abs": inc_12_abs,
            "t_val": t_val,
            "t_12": t_12,
            "Y_pred": Y_pred,
            "n": n_c,
            "k": k,
            "t_stats_ok": t_stats_ok,
            "nb_hors_tunnel": nb_hors_tunnel,
            "tvalues": res_ols.tvalues,
            "pire_idx": pire_idx,
            "valide_ipmvp": valide_ipmvp
        }
        return res

    def creer_modele_composite(nom, res_hiver, res_ete):
        """Combine deux modèles (Hiver + Été) en un seul modèle global."""
        df_global = pd.concat([res_hiver["df_test"], res_ete["df_test"]]).sort_index()
        
        y_real = df_global[energie_choisie]
        y_pred_list = []
        for idx in df_global.index:
            if idx in res_hiver["df_test"].index:
                row = res_hiver["df_test"].loc[idx]
                val = res_hiver["coeffs"]["const"]
                for c in res_hiver["colonnes_X"]: val += res_hiver["coeffs"][c] * row[c]
                y_pred_list.append(val)
            else:
                row = res_ete["df_test"].loc[idx]
                val = res_ete["coeffs"]["const"]
                for c in res_ete["colonnes_X"]: val += res_ete["coeffs"][c] * row[c]
                y_pred_list.append(val)
        
        y_pred = pd.Series(y_pred_list, index=df_global.index)
        y_pred = np.maximum(0, y_pred)
        
        n_tot = 12
        k_tot = res_hiver["k"] + res_ete["k"]
        residus2 = (y_real - y_pred)**2
        rmse_global = math.sqrt(residus2.sum() / (n_tot - k_tot))
        cvrmse_global = rmse_global / y_real.mean()
        biais_global = (y_real.sum() - y_pred.sum()) / y_real.sum()
        
        sst = ((y_real - y_real.mean())**2).sum()
        sse = residus2.sum()
        r2_global = 1 - (sse/sst)
        r2_aj_global = 1 - (1-r2_global) * (n_tot-1)/(n_tot-k_tot-1)
        
        f_global = ((sst - sse) / (k_tot - 1)) / (sse / (n_tot - k_tot)) if sse > 0 else 99.9

        inc_mod_abs_tot = math.sqrt(res_hiver["inc_mod_abs"]**2 + res_ete["inc_mod_abs"]**2)
        inc_12_abs_tot = math.sqrt(res_hiver["inc_12_abs"]**2 + res_ete["inc_12_abs"]**2)
        inc_mod_rel_tot = inc_mod_abs_tot / y_real.sum()
        inc_12_rel_tot = inc_12_abs_tot / y_real.sum()
        
        return {
            "nom": f"[COMPOSITE] {nom}",
            "type": "Composite (2 éq.)",
            "res_hiver": res_hiver,
            "res_ete": res_ete,
            "df_test": df_global,
            "cvrmse": cvrmse_global,
            "r_carre_ajuste": r2_aj_global,
            "biais": biais_global,
            "inc_mod_kwh": inc_mod_abs_tot,
            "inc_mod_pct": inc_mod_rel_tot * 100,
            "inc_12_kwh": inc_12_abs_tot,
            "inc_12_pct": inc_12_rel_tot * 100,
            "rmse": rmse_global,
            "stat_f": f_global,
            "incertitude": inc_12_rel_tot * 100,
            "inc_g_kwh": inc_12_abs_tot,
            "valide": (
                res_hiver["valide_ipmvp"] and
                res_ete["valide_ipmvp"] and
                cvrmse_global < 0.20 and
                r2_aj_global > 0.80 and
                abs(biais_global) < 0.01
            )
        }

    scenarios = [
        {"titre": "Test 1 (Période Totale)", "chauffe_index": list(df_final.index)}
    ]

    ENERGIES_CHAUFFAGE = ["cpcu", "chauffage", "gaz", "fioul", "fuel", "vapeur",
                          "bois", "granulé", "pellet", "biomasse", "géothermie",
                          "réseau de chaleur", "propane", "butane"]
    is_heating = any(mot in mot_cle_energie.lower() for mot in ENERGIES_CHAUFFAGE)
    phase1_label = "Hiver" if is_heating else "Période 1"
    phase2_label = "Été" if is_heating else "Période 2"
    phase1_label_lower = phase1_label.lower()
    phase2_label_lower = phase2_label.lower()

    if True:
        print(f"\n>>> DÉTECTION DES PÉRIODES :")
        
        seuil_conso_nulle = df_final[energie_choisie].max() * 0.01
        idx_ete_conso = df_final[df_final[energie_choisie] <= seuil_conso_nulle].index.tolist()
        
        if len(idx_ete_conso) >= 2:
            dates_ete_conso = df_final.loc[idx_ete_conso, "Date_Str"].tolist()
            idx_chauffe_conso = [i for i in df_final.index if i not in idx_ete_conso]
            print(f"    - Modélisation {phase2_label} via Consommation Nulle : {', '.join(dates_ete_conso)} ({len(idx_chauffe_conso)} mois en {phase1_label_lower})")
            scenarios.append({
                "titre": f"Test ({phase2_label} Forcée par Conso Nulle - {len(idx_ete_conso)}m)",
                "chauffe_index": idx_chauffe_conso
            })

        mois_ete_standard = [6, 7, 8, 9]
        idx_ete_standard = df_final[df_final["Date_Str"].str.startswith(tuple([f"01/0{m}" for m in mois_ete_standard]))].index.tolist()
        if len(idx_ete_standard) > 0 and idx_ete_standard != idx_ete_conso:
            idx_chauffe_standard = [i for i in df_final.index if i not in idx_ete_standard]
            print(f"    - Modélisation {phase2_label} via Calendrier Standard (Juin-Sept) ({len(idx_chauffe_standard)} mois en {phase1_label_lower})")
            scenarios.append({
                "titre": f"Test ({phase2_label} Standard GTB - {len(idx_ete_standard)}m)",
                "chauffe_index": idx_chauffe_standard
            })

        if len(idx_ete_conso) < 2:
            df_tri_dates = df_final.sort_values("Date")
            indices_chrono = df_tri_dates.index.tolist()
            for n_ete in [3, 4, 5]:
                if len(indices_chrono) < n_ete:
                    continue

                meilleur_bloc = None
                meilleure_moyenne = float("inf")
                meilleur_max = float("inf")
                for i in range(len(indices_chrono) - n_ete + 1):
                    bloc = indices_chrono[i:i + n_ete]
                    vals_bloc = df_final.loc[bloc, energie_choisie]
                    moyenne_bloc = vals_bloc.mean()
                    max_bloc = vals_bloc.max()
                    if (moyenne_bloc < meilleure_moyenne) or (
                        math.isclose(moyenne_bloc, meilleure_moyenne) and max_bloc < meilleur_max
                    ):
                        meilleur_bloc = bloc
                        meilleure_moyenne = moyenne_bloc
                        meilleur_max = max_bloc

                if not meilleur_bloc:
                    continue
                bloc_ete = meilleur_bloc
                
                if sorted(bloc_ete) == sorted(idx_ete_conso) or sorted(bloc_ete) == sorted(idx_ete_standard):
                    continue
                    
                idx_chauffe = [i for i in df_final.index if i not in bloc_ete]
                n_chauffe = len(idx_chauffe)
                dates_ete = df_final.loc[bloc_ete, "Date_Str"].tolist()
                print(f"    - Modélisation {phase2_label} Conso Min {n_ete} mois (consécutifs) : {', '.join(dates_ete)}")
                scenarios.append({
                    "titre": f"Test ({phase1_label} {n_chauffe} mois - {phase2_label} {n_ete}m ConsoMin)",
                    "chauffe_index": idx_chauffe
                })

    scenarios_filtres = []
    print(f"\n>>> FILTRE DE COHÉRENCE ({phase1_label} vs {phase2_label}) :")
    for sc in scenarios:
        if "Période Totale" in sc["titre"]:
            scenarios_filtres.append(sc)
            continue
            
        idx_ete = [i for i in df_final.index if i not in sc["chauffe_index"]]
        conso_moy_ete = df_final.loc[idx_ete, energie_choisie].mean()
        conso_moy_chauffe = df_final.loc[sc["chauffe_index"], energie_choisie].mean()
        
        if is_heating:
            if conso_moy_ete >= conso_moy_chauffe:
                 print(f"    Scénario '{sc['titre']}' rejeté : Incohérence ({phase2_label} {conso_moy_ete:.0f} >= {phase1_label} {conso_moy_chauffe:.0f})")
                 continue
            
            if df_final.loc[idx_ete, energie_choisie].max() > conso_moy_chauffe:
                 print(f"    Scénario '{sc['titre']}' rejeté : Un mois de {phase2_label_lower} est trop haut.")
                 continue
                 
            df_tri_dates = df_final.sort_values("Date")
            rejet_transition = False
            for i in range(1, len(df_tri_dates)):
                idx_curr = df_tri_dates.index[i]
                idx_prev = df_tri_dates.index[i-1]
                if idx_curr in idx_ete and idx_prev in sc["chauffe_index"]:
                    if df_final.at[idx_curr, energie_choisie] > df_final.at[idx_prev, energie_choisie]:
                        date_c = df_final.at[idx_curr, 'Date_Str']
                        date_p = df_final.at[idx_prev, 'Date_Str']
                        print(f"    Scénario '{sc['titre']}' rejeté : Hausse anormale au début de {phase2_label_lower} ({date_c} > {date_p})")
                        rejet_transition = True
                        break
                if idx_curr in sc["chauffe_index"] and idx_prev in idx_ete:
                     if df_final.at[idx_curr, energie_choisie] < df_final.at[idx_prev, energie_choisie]:
                        date_c = df_final.at[idx_curr, 'Date_Str']
                        date_p = df_final.at[idx_prev, 'Date_Str']
                        print(f"    Scénario '{sc['titre']}' rejeté : Baisse anormale en fin de {phase2_label_lower} ({date_c} < {date_p})")
                        rejet_transition = True
                        break
            
            if rejet_transition:
                continue

        scenarios_filtres.append(sc)
    
    scenarios = scenarios_filtres

    configurations = [
        {"suffixe": " (Scolaire)",       "vars": ["Jours_Scolaires"]},
        {"suffixe": " (Hors Vacances)",  "vars": ["Jours_Hors_Vac"]},
        {"suffixe": " (Hors Week-end)",  "vars": ["Jours_Hors_WE"]},
        {"suffixe": " (Expert Occup.)",  "vars": ["Indice_Occupation"]}, 
        {"suffixe": " (DJU)",            "vars": ["DJU"]},
        {"suffixe": " (Soleil)",         "vars": ["Soleil"]},
        {"suffixe": " (Vent)",           "vars": ["Vent"]},
        
        {"suffixe": " + DJU/Sco",        "vars": ["DJU", "Jours_Scolaires"]},
        {"suffixe": " + DJU/HVac",       "vars": ["DJU", "Jours_Hors_Vac"]},
        {"suffixe": " + DJU/HWE",        "vars": ["DJU", "Jours_Hors_WE"]},
        {"suffixe": " + DJU/Occup",      "vars": ["DJU", "Indice_Occupation"]},
        {"suffixe": " + DJU/Soleil",     "vars": ["DJU", "Soleil"]},
        {"suffixe": " + DJU/Vent",       "vars": ["DJU", "Vent"]},
        
        {"suffixe": " + Soleil/Sco",     "vars": ["Soleil", "Jours_Scolaires"]},
        {"suffixe": " + Soleil/HVac",    "vars": ["Soleil", "Jours_Hors_Vac"]},
        {"suffixe": " + Soleil/HWE",     "vars": ["Soleil", "Jours_Hors_WE"]},
        {"suffixe": " + Soleil/Occup",   "vars": ["Soleil", "Indice_Occupation"]},
        {"suffixe": " + Soleil/Vent",    "vars": ["Soleil", "Vent"]},
        
        {"suffixe": " + Vent/Sco",       "vars": ["Vent", "Jours_Scolaires"]},
        {"suffixe": " + Vent/HVac",      "vars": ["Vent", "Jours_Hors_Vac"]},
        {"suffixe": " + Vent/HWE",       "vars": ["Vent", "Jours_Hors_WE"]},
        {"suffixe": " + Vent/Occup",     "vars": ["Vent", "Indice_Occupation"]},
        
        {"suffixe": " + Sco/Occup",      "vars": ["Jours_Scolaires", "Indice_Occupation"]},
        {"suffixe": " + HVac/Occup",     "vars": ["Jours_Hors_Vac", "Indice_Occupation"]},
        {"suffixe": " + HWE/Occup",      "vars": ["Jours_Hors_WE", "Indice_Occupation"]},
        
        {"suffixe": " + DJU/Sco/Sol",    "vars": ["DJU", "Jours_Scolaires", "Soleil"]},
        {"suffixe": " + DJU/Sco/Vent",   "vars": ["DJU", "Jours_Scolaires", "Vent"]},
        {"suffixe": " + DJU/Sco/Occup",  "vars": ["DJU", "Jours_Scolaires", "Indice_Occupation"]},
        {"suffixe": " + DJU/Sol/Vent",   "vars": ["DJU", "Soleil", "Vent"]},
        {"suffixe": " + DJU/Sol/Occup",  "vars": ["DJU", "Soleil", "Indice_Occupation"]},
        {"suffixe": " + DJU/Vent/Occup", "vars": ["DJU", "Vent", "Indice_Occupation"]},
        {"suffixe": " + DJU/HVac/Sol",   "vars": ["DJU", "Jours_Hors_Vac", "Soleil"]},
        {"suffixe": " + DJU/HVac/Occup", "vars": ["DJU", "Jours_Hors_Vac", "Indice_Occupation"]},
        {"suffixe": " + DJU/HWE/Sol",    "vars": ["DJU", "Jours_Hors_WE", "Soleil"]},
        {"suffixe": " + DJU/HWE/Occup",  "vars": ["DJU", "Jours_Hors_WE", "Indice_Occupation"]},
        {"suffixe": " + Sol/Vent/Sco",   "vars": ["Soleil", "Vent", "Jours_Scolaires"]},
        {"suffixe": " + Sol/Vent/Occup", "vars": ["Soleil", "Vent", "Indice_Occupation"]},
        {"suffixe": " + Sol/Sco/Occup",  "vars": ["Soleil", "Jours_Scolaires", "Indice_Occupation"]},
        {"suffixe": " + Vent/Sco/Occup", "vars": ["Vent", "Jours_Scolaires", "Indice_Occupation"]},
    ]

    print(f"\n>>> Calcul des combinaisons (Arène) ({len(scenarios)} scénarios × {len(configurations)} configurations) :")

    def stocker_modele_simple(res, sc, label="Valide"):
        """Formate, valide les points estivaux, et stocke dans la liste appropriée."""
        idx_ete = [i for i in df_final.index if i not in sc["chauffe_index"]]
        vals_ete = df_final.loc[idx_ete, energie_choisie] if idx_ete else pd.Series(dtype=float)
        moy_ete = vals_ete.mean() if not vals_ete.empty else 0
        n_ete = len(vals_ete)

        nb_hors_tunnel_ete = 0
        pire_idx_ete = None
        marge_ete = 0
        if is_heating and n_ete >= 2 and moy_ete > 500:
            std_ete = vals_ete.std()
            t90_ete = stats.t.ppf(0.95, n_ete - 1)
            marge_ete = t90_ete * std_ete * math.sqrt(1 + 1/n_ete)
            residus_ete = abs(vals_ete - moy_ete)
            nb_hors_tunnel_ete = int(((residus_ete > marge_ete) | (vals_ete > 2.0 * moy_ete)).sum())
            if nb_hors_tunnel_ete > 0:
                pire_idx_ete = residus_ete.idxmax()

        nb_hors_total = res["nb_hors_tunnel"] + nb_hors_tunnel_ete
        total_kwh_an = df_final[energie_choisie].sum()
        conso_chauffe = df_final.loc[sc["chauffe_index"], energie_choisie].sum()
        inc_mod_pct = (res["inc_mod_abs"] / conso_chauffe) * 100 if conso_chauffe > 0 else 0
        inc_12_pct = (res["inc_12_abs"] / total_kwh_an) * 100 if total_kwh_an > 0 else 0
        
        entree = {
            "nom": res["nom"], "type": "Simple", "n_chauffe": res["n"],
            "r_carre_ajuste": res["r_carre_aj"], "cvrmse": res["cvrmse"], "biais": res["biais"],
            "inc_mod_kwh": res["inc_mod_abs"], "inc_mod_pct": inc_mod_pct,
            "inc_12_kwh": res["inc_12_abs"], "inc_12_pct": inc_12_pct,
            "incertitude": inc_12_pct, "inc_g_kwh": res["inc_12_abs"],
            "res_hiver": res, "moyenne_ete": moy_ete, "marge_ete": marge_ete,
            "valide": True, "nb_hors_tunnel": nb_hors_total, "nb_hors_total": nb_hors_total,
            "colonnes_X": res["colonnes_X"], "stat_f": res["stat_f"]
        }
        if label == "Valide" and res["valide_ipmvp"] and nb_hors_total == 0:
            modeles_valides.append(entree)
        elif label == "Valide" and nb_hors_total == 1 and res["n"] >= 8:
            if pire_idx_ete is not None:
                try:
                    date_exclu = df_final.loc[pire_idx_ete, "Date"].strftime("%m/%y")
                except:
                    date_exclu = "MoisX"
                nom_opt = f"{res['nom']} [Opt Été Exclu: {date_exclu}]"
                entree_opt = dict(entree)
                entree_opt["nom"] = f"[OPTION 1pt Exclu] {nom_opt}"
                vals_ete_propre = vals_ete.drop(index=pire_idx_ete)
                entree_opt["moyenne_ete"] = vals_ete_propre.mean() if len(vals_ete_propre) > 0 else 0
                entree_opt["nb_hors_tunnel"] = 0
                modeles_outlier.append(entree_opt)
            else:
                pire_idx = res["pire_idx"]
                try:
                    date_exclu = df_final.loc[pire_idx, "Date"].strftime("%m/%y")
                except:
                    date_exclu = "MoisX"
                nom_opt = f"{res['nom']} [Opt Hiver Exclu: {date_exclu}]"
                df_propre = df_final.loc[sc["chauffe_index"]].drop(index=pire_idx).copy()
                res_opt = tester_modele(nom_opt, df_propre, res["colonnes_X"], muet=True)
                if res_opt and res_opt["valide_ipmvp"] and res_opt["nb_hors_tunnel"] == 0:
                    entree_opt = dict(entree)
                    entree_opt["nom"] = f"[OPTION 1pt Exclu] {nom_opt}"
                    entree_opt["res_hiver"] = res_opt
                    entree_opt["r_carre_ajuste"] = res_opt["r_carre_aj"]
                    entree_opt["cvrmse"] = res_opt["cvrmse"]
                    entree_opt["inc_mod_kwh"] = res_opt["inc_mod_abs"]
                    conso_chauffe_propre = df_propre[energie_choisie].sum()
                    entree_opt["inc_mod_pct"] = (res_opt["inc_mod_abs"] / conso_chauffe_propre) * 100 if conso_chauffe_propre > 0 else 0
                    entree_opt["inc_12_pct"] = (res_opt["inc_12_abs"] / total_kwh_an) * 100 if total_kwh_an > 0 else 0
                    entree_opt["inc_g_kwh"] = entree_opt["inc_12_kwh"]
                    entree_opt["incertitude"] = entree_opt["inc_12_pct"]
                    entree_opt["nb_hors_tunnel"] = 0
                    modeles_outlier.append(entree_opt)
        elif label == "Outlier" and nb_hors_total == 0:
            entree["nom"] = f"[OPTION 1pt Exclu] {res['nom']}"
            modeles_outlier.append(entree)

    for sc in scenarios:
        for config in configurations:
            if not is_heating and len(sc["chauffe_index"]) < len(df_final):
                continue
                
            df_test = df_final.loc[sc["chauffe_index"]].copy()
            nom = f"{sc['titre']} - {config['suffixe']}"
            res = tester_modele(nom, df_test, config["vars"], muet=True)
            if res is None: continue
            stocker_modele_simple(res, sc, "Valide")

    for sc in scenarios:
        idx_ete = [i for i in df_final.index if i not in sc["chauffe_index"]]
        if len(idx_ete) < 3: continue
        meilleurs_hiver = []
        for config in configurations:
            r = tester_modele("Hiver", df_final.loc[sc["chauffe_index"]], config["vars"], muet=True)
            if r and r["valide_ipmvp"]: meilleurs_hiver.append(r)
        meilleurs_ete = []
        configs_ete = configurations if not is_heating else [c for c in configurations if len(c["vars"]) == 1]
        for v_config in configs_ete:
            r = tester_modele("Été", df_final.loc[idx_ete], v_config["vars"], muet=True)
            if r and r["valide_ipmvp"]: meilleurs_ete.append(r)
        for mh in meilleurs_hiver:
            for me in meilleurs_ete:
                comp = creer_modele_composite(
                    f"{sc['titre']} (H:{mh['colonnes_X']} / E:{me['colonnes_X']})", mh, me)
                if comp["valide"]: modeles_valides.append(comp)

    def tracer_chrono(modele, df_base, titre_suffix="", outlier_idx=None):
        """Trace UNIQUEMENT le graphique chronologique (suivi temporel)."""
        df_plot = df_base.copy()
        y_theorique = []
        for _, row in df_plot.iterrows():
            if _ in modele["df_test"].index:
                val = modele["coeffs"]['const']
                for var in modele['colonnes_X']:
                    val += modele["coeffs"][var] * row[var]
                y_theorique.append(val)
            else:
                y_theorique.append(modele['moyenne_ete'])
        df_plot["Y_theorique"] = y_theorique
        
        if len(modele['colonnes_X']) == 1:
            col = modele['colonnes_X'][0]
            x_array = df_plot[col]
            mean_x = modele["df_test"][col].mean()
            ss_x = ((modele["df_test"][col] - mean_x)**2).sum()
            n_c_val = len(modele["df_test"])
            marge = modele["rmse"] * modele["t_g"] * np.sqrt(1 + 1/n_c_val + ((x_array - mean_x)**2) / ss_x)
        else:
            marge = modele["rmse"] * modele["t_g"]

        fig, ax1 = plt.subplots(figsize=(11, 6))
        
        ax1.plot(df_plot["Date_Fin"], df_plot[energie_choisie], marker='o', color='black', label="Facture Réelle (Fin de période)")
        ax1.plot(df_plot["Date_Fin"], df_plot["Y_theorique"], marker='x', color='red', linestyle='--', label="Modèle IPMVP (Fin de période)")
        
        ax1.fill_between(df_plot["Date_Fin"], df_plot["Y_theorique"] - marge, df_plot["Y_theorique"] + marge,
                         color='red', alpha=0.1, label="Incertitude 90%")
        
        if outlier_idx is not None and outlier_idx in df_plot.index:
            date_fin_out = df_plot.loc[outlier_idx, "Date_Fin"]
            conso_out = df_plot.loc[outlier_idx, energie_choisie]
            ax1.scatter([date_fin_out], [conso_out], color='crimson', marker='X', s=200, zorder=5, label=" Point hors tunnel")
        
        ax1.set_xlabel("Date de relevé (Fin de facture)")
        ax1.set_ylabel(f"Consommation {energie_choisie.upper()} (kWh)", color='black')
        ax1.tick_params(axis='y', labelcolor='black')
        
        date_debut_projet = df_plot["Date"].iloc[0]
        label_debut = date_debut_projet.strftime("%d/%m/%y")
        
        all_ticks = [date_debut_projet] + list(df_plot["Date_Fin"])
        all_labels = [label_debut] + list(df_plot["Date_Str"])
        
        ax1.set_xticks(all_ticks)
        ax1.set_xticklabels(all_labels, rotation=45)
        ax1.set_xlim(left=date_debut_projet - pd.Timedelta(days=5))
        ax1.legend(loc="upper left")
        ax1.grid(True, linestyle=':', alpha=0.6)
        for i, row in df_plot.iterrows():
            if i not in modele["df_test"].index:
                d_start = row["Date"]
                d_end = d_start + (row["Date_Milieu"] - d_start) * 2
                ax1.axvspan(d_start, d_end, facecolor='orange', alpha=0.15)
        plt.title(f"Suivi Chronologique ({energie_choisie.upper()}) — {titre_suffix}")
        fig.tight_layout()
        filename = f"chrono_{nom_fich_clean}_{energie_choisie}_{titre_suffix.replace(' ', '_')}.png"
        plt.savefig(filename)
        print(f"   Export graphique : {filename}")

    def tracer_nuage_modele(modele, df_final):
        """Nuage de points par variable, code couleur Hiver/Été, droite de régression."""
        if modele["type"] == "Simple":
            parties = [("Hiver", modele["res_hiver"], "dodgerblue", "steelblue")]
            idx_ete = [i for i in df_final.index if i not in modele["res_hiver"]["df_test"].index]
            if idx_ete:
                parties_ete = [("Été (talon moyen)", None, "orange", "darkorange")]
                df_ete_pts = df_final.loc[idx_ete]
            else:
                parties_ete = []
                df_ete_pts = pd.DataFrame()
        else:
            parties = [
                ("Hiver (Éq.1)", modele["res_hiver"], "dodgerblue", "steelblue"),
                ("Été (Éq.2)", modele["res_ete"], "tomato", "darkred"),
            ]
            parties_ete = []
            df_ete_pts = pd.DataFrame()

        vars_hiver = modele["res_hiver"]["colonnes_X"]
        vars_ete = modele["res_ete"]["colonnes_X"] if modele["type"] != "Simple" else []
        toutes_vars = list(dict.fromkeys(vars_hiver + vars_ete))

        nb_vars = len(toutes_vars)
        fig, axes = plt.subplots(1, nb_vars, figsize=(6 * nb_vars, 5), squeeze=False)
        axes = axes[0]

        for ax_idx, var in enumerate(toutes_vars):
            ax = axes[ax_idx]

            df_h = modele["res_hiver"]["df_test"]
            if var in df_h.columns:
                ax.scatter(df_h[var], df_h[energie_choisie],
                           color="dodgerblue", marker="o", zorder=3,
                           label="Hiver – Réel")
                rh = modele["res_hiver"]
                y_hat_h = rh["coeffs"]["const"] + sum(rh["coeffs"][c] * df_h[c] for c in rh["colonnes_X"])
                ax.scatter(df_h[var], y_hat_h,
                           color="steelblue", marker="s", alpha=0.7, zorder=3,
                           label="Hiver – Modèle")
                if var in vars_hiver:
                    x_sort = np.sort(df_h[var].unique())
                    y_line = []
                    for xv in x_sort:
                        yv = rh["coeffs"]["const"] + rh["coeffs"][var] * xv
                        for ov in vars_hiver:
                            if ov != var:
                                yv += rh["coeffs"][ov] * df_h[ov].mean()
                        y_line.append(yv)
                    ax.plot(x_sort, y_line, color="steelblue", linestyle="--",
                            linewidth=1.5, label="Hiver – Droite régression")

            if modele["type"] != "Simple":
                df_e = modele["res_ete"]["df_test"]
                if var in df_e.columns:
                    ax.scatter(df_e[var], df_e[energie_choisie],
                               color="tomato", marker="^", zorder=3,
                               label="Été – Réel")
                    re = modele["res_ete"]
                    y_hat_e = re["coeffs"]["const"] + sum(re["coeffs"][c] * df_e[c] for c in re["colonnes_X"])
                    ax.scatter(df_e[var], y_hat_e,
                               color="darkred", marker="s", alpha=0.7, zorder=3,
                               label="Été – Modèle")
                    if var in vars_ete:
                        x_sort_e = np.sort(df_e[var].unique())
                        y_line_e = []
                        for xv in x_sort_e:
                            yv = re["coeffs"]["const"] + re["coeffs"][var] * xv
                            for ov in vars_ete:
                                if ov != var:
                                    yv += re["coeffs"][ov] * df_e[ov].mean()
                            y_line_e.append(yv)
                        ax.plot(x_sort_e, y_line_e, color="darkred", linestyle="--",
                                linewidth=1.5, label="Été – Droite régression")
            elif var in df_final.columns and not df_ete_pts.empty:
                ax.scatter(df_ete_pts[var], df_ete_pts[energie_choisie],
                           color="orange", marker="^", alpha=0.8, zorder=3,
                           label="Été – Talon (hors modèle)")

            ax.set_xlabel(var)
            if ax_idx == 0:
                ax.set_ylabel(f"Consommation {energie_choisie.upper()} (kWh)")
            ax.set_title(f"Régression – Variable {var}")
            ax.legend(fontsize=8)
            ax.grid(True, linestyle=":", alpha=0.5)

        fig.suptitle(f"{onglet_cible}\nNuages de Points — {modele['nom']}", fontsize=10, y=1.01)
        fig.tight_layout()
        filename = f"nuage_{nom_fich_clean}_{energie_choisie}.png"
        plt.savefig(filename, bbox_inches="tight")
        print(f"   Graphique nuage sauvegardé : {filename}")

    n_scenarios = len(scenarios)
    n_configs = len(configurations)
    n_total_comb = n_scenarios * n_configs
    print(f"\n>>> SYNTHÈSE DES TESTS :")
    print(f"    - {n_scenarios} scénarios de périodes testés.")
    print(f"    - {n_configs} configurations de variables par période.")
    print(f"    - TOTAL : {n_total_comb} combinaisons mathématiques analysées.")
    print(f"    - RÉSULTAT : {len(modeles_valides)} modèles valides trouvés.")

    if not modeles_valides:
        print("\nAUCUN MODÈLE VALIDE TROUVÉ respectant les critères IPMVP (Signes, T-stats, CVRMSE).")
    else:
        modeles_valides.sort(key=lambda x: x["incertitude"])
        
        def est_expert(m):
            if m["type"] == "Simple":
                return "Indice_Occupation" in m["res_hiver"]["colonnes_X"]
            else:
                return "Indice_Occupation" in m["res_hiver"]["colonnes_X"] or "Indice_Occupation" in m["res_ete"]["colonnes_X"]

        officiels = [m for m in modeles_valides if not est_expert(m)]
        experts = [m for m in modeles_valides if est_expert(m)]
        
        meilleur_absolu = modeles_valides[0]
        meilleur = meilleur_absolu
        
        print(f"=== Modèle optimal retenu : {meilleur['nom']} ===")
        print(f" - Type de modèle    : {meilleur['type']}")
        print(f" - CVRMSE (Précision): {meilleur['cvrmse']*100:.2f} %")
        print(f" - R² Ajusté         : {meilleur['r_carre_ajuste']:.4f}")
        print(f" - Biais (NMBE)      : {meilleur['biais']*100:+.2f} %")
        print(f" - Incertitude Modèle: ± {meilleur['inc_mod_kwh']:.0f} kWh ({meilleur['inc_mod_pct']:.2f} %)")
        print(f" - Incertitude (12m) : ± {meilleur['inc_12_kwh']:.0f} kWh ({meilleur['inc_12_pct']:.2f} %)")
        
        if meilleur["type"] == "Simple":
            m = meilleur["res_hiver"]
            print(f" - Équation {phase1_label:<9}: Y = " + " + ".join([f"{m['coeffs'][c]:.2f}*{c}" for c in m["colonnes_X"]]) + f" + {m['coeffs']['const']:.2f}")
            print(f" - Niveau {phase2_label} Const.: {meilleur['moyenne_ete']:.0f} kWh/mois")
        else:
            mh, me = meilleur["res_hiver"], meilleur["res_ete"]
            print(f" - Équation {phase1_label:<9}: Y = " + " + ".join([f"{mh['coeffs'][c]:.2f}*{c}" for c in mh["colonnes_X"]]) + f" + {mh['coeffs']['const']:.2f}")
            print(f" - Équation {phase2_label:<9}: Y = " + " + ".join([f"{me['coeffs'][c]:.2f}*{c}" for c in me["colonnes_X"]]) + f" + {me['coeffs']['const']:.2f}")

        print("\n" + "=" * 130)
        print(f" TOUS LES MODÈLES VALIDES POUR : {energie_choisie.upper()} ({len(modeles_valides)} modèle(s) trouvé(s))")
        print("=" * 130)
        hdr = f"{'Rang':<4} | {'Modèle':<55} | {'Type':<12} | {'R² Adj':<8} | {'CVRMSE':<8} | {'RMSE':<10} | {'Inc.Mod(kWh)':<14} | {'Inc.Mod(%)':<11} | {'Inc.12m(kWh)':<14} | {'Inc.12m(%)'}"
        print(hdr)
        print("-" * len(hdr))
        for i, m in enumerate(modeles_valides):
            rmse_val = m["res_hiver"]["rmse"] if m["type"] == "Simple" else "-"
            inc_mod_kwh = m["inc_mod_kwh"]
            inc_mod_pct = m["inc_mod_pct"]
            inc_12_kwh = m["inc_12_kwh"]
            inc_12_pct = m["inc_12_pct"]
            rmse_disp = f"{rmse_val:.0f}" if m["type"] == "Simple" else "-"
            print(f"{i+1:<4} | {m['nom'][:55]:<55} | {m['type']:<12} | {m['r_carre_ajuste']:<8.4f} | {m['cvrmse']*100:<7.2f}% | {rmse_disp:<10} | {inc_mod_kwh:<14.0f} | {inc_mod_pct:<10.2f}% | {inc_12_kwh:<14.0f} | {inc_12_pct:.2f}%")
        print("-" * len(hdr))

        def tracer_chrono_vainqueur(modele, df_final):
            df_plot = df_final.copy()
            y_pred_list = []
            marge_list = []

            for idx in df_plot.index:
                if modele["type"] == "Simple":
                    if idx in modele["res_hiver"]["df_test"].index:
                        m_ref = modele["res_hiver"]
                        val = m_ref["coeffs"]["const"]
                        for c in m_ref["colonnes_X"]: val += m_ref["coeffs"][c] * df_plot.loc[idx, c]
                        y_pred_list.append(val)
                        if len(m_ref["colonnes_X"]) == 1:
                            col = m_ref["colonnes_X"][0]
                            x_i = df_plot.loc[idx, col]
                            mean_x = m_ref["df_test"][col].mean()
                            ss_x = ((m_ref["df_test"][col] - mean_x)**2).sum()
                            marge_i = m_ref["rmse"] * m_ref["t_val"] * math.sqrt(1 + 1/m_ref["n"] + ((x_i - mean_x)**2) / ss_x)
                        else:
                            marge_i = m_ref["rmse"] * m_ref["t_val"]
                        marge_list.append(marge_i)
                    else:
                        y_pred_list.append(modele["moyenne_ete"])
                        marge_ete = modele.get("marge_ete", 0)
                        marge_list.append(marge_ete if marge_ete > 0 else 0)
                else:
                    m_ref = modele["res_hiver"] if idx in modele["res_hiver"]["df_test"].index else modele["res_ete"]
                    val = m_ref["coeffs"]["const"]
                    for c in m_ref["colonnes_X"]: val += m_ref["coeffs"][c] * df_plot.loc[idx, c]
                    y_pred_list.append(val)
                    marge_list.append(m_ref["rmse"] * m_ref["t_val"])

            df_plot["Y_pred"] = y_pred_list
            df_plot["Y_pred"] = np.maximum(0, df_plot["Y_pred"])
            
            df_plot["Marge"] = marge_list

            fig, ax = plt.subplots(figsize=(13, 6))
            ax.plot(df_plot["Date_Fin"], df_plot[energie_choisie], 'k-o', label="Réel", zorder=3)
            ax.plot(df_plot["Date_Fin"], df_plot["Y_pred"], 'r--x', label="Modèle IPMVP", zorder=3)
            ax.fill_between(
                df_plot["Date_Fin"],
                df_plot["Y_pred"] - df_plot["Marge"],
                df_plot["Y_pred"] + df_plot["Marge"],
                color='red', alpha=0.12, label="Tunnel de confiance 90%"
            )

            ticks = list(df_plot["Date_Fin"])
            labels = list(df_plot["Date_Str"])
            ax.set_xticks(ticks)
            ax.set_xticklabels(labels, rotation=45)
            ax.set_xlabel("Date de relevé (Fin de facture)")
            ax.set_ylabel(f"Consommation {energie_choisie.upper()} (kWh)")
            ax.set_xlim(left=df_plot["Date"].iloc[0] - pd.Timedelta(days=5))
            ax.legend(loc="upper left")
            ax.grid(True, linestyle=':', alpha=0.5)

            plt.title(f"{onglet_cible}\nSuivi Chronologique Final ({energie_choisie.upper()}) — {modele['nom']}")
            plt.tight_layout()
            filename = f"recollement_{nom_fich_clean}_{energie_choisie}.png"
            plt.savefig(filename)
            print(f"\nGraphique de recollement sauvegardé : {filename}")

        tracer_chrono_vainqueur(meilleur, df_final)
        tracer_nuage_modele(meilleur, df_final)

        rows_export = []
        for m in modeles_valides:
            rh = m["res_hiver"]
            if m["type"] == "Simple":
                vars_hiver = ", ".join(rh["colonnes_X"])
                vars_ete = "Moyenne constante"
                eq_hiver = "Y=" + "+".join([f"{rh['coeffs'][c]:.2f}*{c}" for c in rh["colonnes_X"]]) + f"+{rh['coeffs']['const']:.2f}"
                eq_ete = f"{m['moyenne_ete']:.0f} kWh/mois"
                rmse_v = rh["rmse"]
                stat_f_v = rh["stat_f"]
            else:
                re = m["res_ete"]
                vars_hiver = ", ".join(rh["colonnes_X"])
                vars_ete = ", ".join(re["colonnes_X"])
                eq_hiver = "Y=" + "+".join([f"{rh['coeffs'][c]:.2f}*{c}" for c in rh["colonnes_X"]]) + f"+{rh['coeffs']['const']:.2f}"
                eq_ete = "Y=" + "+".join([f"{re['coeffs'][c]:.2f}*{c}" for c in re["colonnes_X"]]) + f"+{re['coeffs']['const']:.2f}"
                rmse_v = None
                stat_f_v = None
            rows_export.append({
                "Site": onglet_cible,
                "Énergie": energie_choisie,
                "Modèle": m["nom"],
                "Type": m["type"],
                f"Variables {phase1_label}": vars_hiver,
                f"Variables {phase2_label}": vars_ete,
                f"Équation {phase1_label}": eq_hiver,
                f"Équation {phase2_label}": eq_ete,
                "R² Ajusté": round(m["r_carre_ajuste"], 4),
                "CVRMSE (%)": round(m["cvrmse"] * 100, 2),
                "Biais NMBE (%)": round(m["biais"] * 100, 4),
                "RMSE (kWh)": round(rmse_v, 1) if rmse_v else None,
                "Stat F": round(stat_f_v, 2) if stat_f_v else None,
                "Inc. Modèle (kWh)": round(m["inc_mod_kwh"], 0),
                "Inc. Modèle (%)": round(m["inc_mod_pct"], 2),
                "Inc. 12 mois (kWh)": round(m["inc_12_kwh"], 0),
                "Inc. 12 mois (%)": round(m["inc_12_pct"], 2),
            })

        import os
        from openpyxl import load_workbook, Workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.utils import get_column_letter

        def construire_rows(liste_modeles):
            """Convertit une liste de modèles en liste de dicts pour l'export."""
            rows = []
            for m in liste_modeles:
                rh = m["res_hiver"]
                if m["type"] == "Simple":
                    rmse_v, stat_f_v = rh["rmse"], rh["stat_f"]
                    vars_hiver = ", ".join(rh["colonnes_X"])
                    vars_ete = "Moyenne constante"
                    eq_hiver = "Y=" + "+".join([f"{rh['coeffs'][c]:.2f}*{c}" for c in rh["colonnes_X"]]) + f"+{rh['coeffs']['const']:.2f}"
                    eq_ete = f"{m['moyenne_ete']:.0f} kWh/mois"
                else:
                    re = m["res_ete"]
                    vars_hiver = ", ".join(rh["colonnes_X"])
                    vars_ete = ", ".join(re["colonnes_X"])
                    eq_hiver = "Y=" + "+".join([f"{rh['coeffs'][c]:.2f}*{c}" for c in rh["colonnes_X"]]) + f"+{rh['coeffs']['const']:.2f}"
                    eq_ete = "Y=" + "+".join([f"{re['coeffs'][c]:.2f}*{c}" for c in re["colonnes_X"]]) + f"+{re['coeffs']['const']:.2f}"
                    rmse_v, stat_f_v = m.get("rmse"), m.get("stat_f")
                
                data_row = {
                    "Site": onglet_cible,
                    "Énergie": energie_choisie,
                    "Modèle": m["nom"],
                    "Type": m["type"],
                    f"Variables {phase1_label}": vars_hiver,
                    f"Variables {phase2_label}": vars_ete,
                    "R² Ajusté": round(m["r_carre_ajuste"], 4),
                    "CVRMSE (%)": round(m["cvrmse"] * 100, 2),
                    "Biais NMBE (%)": round(m["biais"] * 100, 4),
                    "RMSE (kWh)": round(rmse_v, 1) if rmse_v else None,
                    "Stat F": round(stat_f_v, 2) if stat_f_v else None,
                    "Inc. Modèle (kWh)": round(m["inc_mod_kwh"], 0),
                    "Inc. Modèle (%)": round(m["inc_mod_pct"], 2),
                    "Inc. 12 mois (kWh)": round(m["inc_12_kwh"], 0),
                    "Inc. 12 mois (%)": round(m["inc_12_pct"], 2),
                }
                
                if m["type"] == "Simple":
                    for c in rh["colonnes_X"]:
                        data_row[f"t-stat {c}"] = round(rh["tvalues"][c], 2)
                else:
                    for c in rh["colonnes_X"]:
                        data_row[f"t-stat {c} (H)"] = round(rh["tvalues"][c], 2)
                    for c in re["colonnes_X"]:
                        data_row[f"t-stat {c} (E)"] = round(re["tvalues"][c], 2)
                        
                rows.append(data_row)
            return rows

        def ecrire_onglet_excel(wb, nom_onglet, df_data, couleur_header="1F4E79"):
            """Écrit un onglet formaté dans le classeur openpyxl."""
            if nom_onglet in wb.sheetnames:
                del wb[nom_onglet]
            ws = wb.create_sheet(title=nom_onglet)

            font_entete = Font(bold=True, color="FFFFFF", size=10)
            fill_entete = PatternFill("solid", fgColor=couleur_header)
            align_centre = Alignment(horizontal="center", vertical="center", wrap_text=True)
            border_fin = Border(right=Side(style="thin", color="BBBBBB"))
            couleur_simple = "EBF5FB"
            couleur_compo  = "FEF9E7"
            font_data = Font(size=9)
            align_gauche = Alignment(horizontal="left", vertical="center")
            align_num = Alignment(horizontal="right", vertical="center")

            colonnes = list(df_data.columns)
            ws.append(colonnes)
            for col_idx, _ in enumerate(colonnes, 1):
                cell = ws.cell(row=1, column=col_idx)
                cell.font = font_entete
                cell.fill = fill_entete
                cell.alignment = align_centre
                cell.border = border_fin

            for row_idx, row_data in enumerate(df_data.itertuples(index=False), 2):
                row_vals = list(row_data)
                ws.append(row_vals)
                type_modele = row_vals[colonnes.index("Type")] if "Type" in colonnes else ""
                fill = PatternFill("solid", fgColor=couleur_compo if "Composite" in str(type_modele) else couleur_simple)
                for col_idx in range(1, len(colonnes) + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    cell.fill = fill
                    cell.font = font_data
                    col_name = colonnes[col_idx - 1]
                    cell.alignment = align_num if any(x in col_name for x in ["R²", "CVRMSE", "Biais", "RMSE", "Stat", "Inc.", "%"]) else align_gauche

            for col_idx, col_name in enumerate(colonnes, 1):
                max_len = max(len(str(col_name)), *(len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(2, ws.max_row + 1)))
                ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 3, 45)

            ws.auto_filter.ref = ws.dimensions
            ws.freeze_panes = "A2"
            return ws

        if os.path.exists(fichier_export):
            wb = load_workbook(fichier_export)
        else:
            wb = Workbook()
            if "Sheet" in wb.sheetnames:
                del wb["Sheet"]

        nom_base = nettoyer_nom_excel(energie_choisie)[:15]
        df_all_v = pd.DataFrame(construire_rows(modeles_valides)).sort_values("Inc. 12 mois (%)", ascending=True) if modeles_valides else pd.DataFrame()
        if not df_all_v.empty:
            df_synth = df_all_v.head(3).copy()
            df_synth.insert(0, "Sélection", ["TOP GAGNANT" if i==0 else f"Top {i+1}" for i in range(len(df_synth))])
            ecrire_onglet_excel(wb, f"{nom_base} - Synth", df_synth, couleur_header="1F4E79")
            
            ecrire_onglet_excel(wb, f"{nom_base} - Valides", df_all_v, couleur_header="2E75B6")
            print(f"\nGénération des onglets Synthèse et Valides.")

        df_options = pd.DataFrame(construire_rows(modeles_outlier)).sort_values("Inc. 12 mois (%)", ascending=True) if modeles_outlier else pd.DataFrame()
        if not df_options.empty:
            ecrire_onglet_excel(wb, f"{nom_base} - Outliers", df_options, couleur_header="7B3F00")
            print(f"     Onglet '{nom_base} - Outliers' : {len(df_options)} options.")

        df_details_meteo = df_final[['DJU', 'Soleil', 'Vent']].copy()
        df_details_meteo.columns = ['DJU Mensuel', 'Soleil Mensuel (Wh/m2)', 'Vent Moyen Mensuel (km/h)']
        ecrire_onglet_excel(wb, f"{nom_base} - Météo M", df_details_meteo, couleur_header="37474F")

        try:
            date_min = df_final['Date'].min()
            date_max = df_final['Date_Fin'].max()
            mask = (df_meteo_daily['Date'] >= date_min) & (df_meteo_daily['Date'] <= date_max)
            df_daily_export = df_meteo_daily.loc[mask, ['Date', 'DJU_18', 'Soleil_Wh_m2', 'Vent_kmh']].copy()
            df_daily_export.columns = ['Date', 'DJU Journalier', 'Soleil Journalier (Wh/m2)', 'Vent Journalier (km/h)']
            ecrire_onglet_excel(wb, f"METEO JOURNALIER – {nom_base}", df_daily_export, couleur_header="455A64")
        except:
            pass

        try:
            abs_path = os.path.abspath(fichier_export)
            wb.save(abs_path)
            print(f"\nEXCEL CRÉÉ : {abs_path}")
            print(f"     Filtres activés — triable par R², CVRMSE, Inc. 12 mois, etc.")
        except PermissionError:
            from datetime import datetime
            ts = datetime.now().strftime("%H%M%S")
            fichier_alt = fichier_export.replace(".xlsx", f"_{ts}.xlsx")
            abs_path_alt = os.path.abspath(fichier_alt)
            wb.save(abs_path_alt)
            print(f"\nFichier ouvert dans Excel - sauvegarde alternative : {abs_path_alt}")
            print(f"    Fermez Excel et relancez pour écraser le fichier principal.")

MOTS_CLES_ENERGIES = [
    "cpcu", "réseau de chaleur", "vapeur", "steam", "district heat",
    "gaz", "gas",
    "électric", "electric", "électrique", "electrique",
    "bois", "granulé", "pellet", "biomasse", "biomass",
    "géothermie", "geotherm", "pompe à chaleur", "heat pump","pac",
    "froid", "climatisation", "eau glacée", "chilled",
    "solaire", "solar", "photovoltaïque", "photovoltaic",
    "eau chaude", "hot water",
]

energies_detectees = []
for mot in MOTS_CLES_ENERGIES:
    for row_idx, row in df_brut.iterrows():
        for val in row:
            if isinstance(val, str) and mot.lower() in val.lower():
                energies_detectees.append(mot)
                break
        else:
            continue
        break

if energies_detectees:
    print(f"\n>>> Énergies détectées dans cet onglet : {', '.join(energies_detectees)}")
else:
    print("\nATTENTION : Aucune énergie reconnue dans cet onglet. Vérifiez le fichier Excel.")

for energie in energies_detectees:
    analyser_energie(energie, df_brut, df_daily, nom_site=onglet_cible, fichier_export=fichier_export)

plt.show()