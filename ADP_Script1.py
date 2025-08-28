# -*- coding: utf-8 -*-
"""
Created on Thu Jun 12 10:59:49 2025
@author: SAWADOIB
"""

import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker


#===================================================================================
#importer la feuille et la stocker dans un exccelfile
#path est le chemin d'accès du fichier et xls est la variable stockant le excelfile
#df_compt_ouvr : variable stockant la première feuille 'Compteurs - Ouvrages référence'
#df_masse_eau : stocke la 4ème feuille 'Volume - masse d'eau'
#df_point_prel : stocke la 3ème feuille Volume - Point prélèvement

#===================================================================================

#Charger le fichier Excel avec plusieurs feuilles
path ='C:/Users/SAWADOIB/OneDrive - LES AGENCES DE L\'EAU/Bureau/StageBDLISA_SAWADOGO/AESN/Scripts/2019_Volumes_prélevés_par_point_de_prélèvement_et_par_masse_d\'eau.xlsx'
xls = pd.ExcelFile(path)

#Récupère la liste des noms de feuilles
noms_feuilles = xls.sheet_names

# Affiche le nombre de feuilles et leurs noms
print(f"Nombre de feuilles : {len(noms_feuilles)}")
print("Feuilles disponibles :", xls.sheet_names)

# Lire les feuilles pertinentes
df_point_prel = pd.read_excel(xls, sheet_name='Volume - Point Prélèvement', skiprows=9,skipfooter=1)
df_masse_eau = pd.read_excel(xls, sheet_name='Volume - Masse d\'eau', skiprows=9,skipfooter=2)
df_compt_ouvr = pd.read_excel(xls, sheet_name='Compteurs - Ouvrages référence', skiprows=9,skipfooter=1)


#================================================================================
###Compilation des fonctions de visualisation###

#Tracé de camembert
def Plot_camembert (variable, nom):
    colors = plt.cm.Paired(range(len(variable)))
    fig, ax = plt.subplots(figsize=(8,8))
    wedges,texts,autotexts = ax.pie(variable,labels=variable.index, 
                            autopct = lambda pct:f"{pct:.1f}".replace('.',',')+"%",
                            startangle = 90, colors = colors,
                            textprops={'fontsize':12})    
    ax.set_title(nom, fontsize=14, fontweight='bold')
    ax.axis('equal') 
    plt.tight_layout()
    return plt.show()

#Tracé des histogrammes
def Plot_charts (variable, titre, xlabel_name, ylabel_name, rotation):
    variable = variable.sort_values(ascending=False)
    plt.figure(figsize=(12, 8))
    ax = variable.plot(kind='bar')
    plt.title(titre)
    plt.xlabel(xlabel_name)
    plt.ylabel(ylabel_name)
    ax.set_title(titre, fontsize=14, fontweight='bold')
    # Ajout de la grille
    plt.grid(True, which='major', axis='y',linestyle=':',linewidth=0.5, alpha=0.7)
    ax.set_axisbelow(True)
    
    # Affichage des valeurs en millions (1e6) sur l'axe des ordonnées
    ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda x, _: f'{x*1e-6:.0f}'))
    
    #Ajout de l'annotation '10⁹' au sommet de l'axe des ordonnées
    ax.annotate('10^6', xy=(0, 1), xycoords=('axes fraction', 'axes fraction'),
                xytext=(0,5), textcoords='offset points',ha='left',
                va='bottom', fontsize=12)
    plt.xticks(rotation=rotation)
    plt.tight_layout()
    return plt.show()

#tracé de Courbes
def plot_courbe (variable,titre,x_name, y_name):
    plt.figure(figsize=(8, 5))
    plt.plot(variable, marker='o', linestyle='-', color='blue')
    plt.title(titre)
    plt.xlabel(x_name)
    plt.ylabel(y_name)
    plt.grid(True)
    plt.tight_layout()
    return plt.show()

#=====================================================================================
#Variables d'exploration des feuilles individuellement sur tous)

#description des variables:
 #Volume_prel : variable contenant les volumes prélevé par point de prélèvement
    
#définition et abréviations:
    # df = dataframe
    # ('###') = ligne problématique ou opération non pertinente
#====================================================================================

        #=========================================
        #
        #script - 1ère sheet: feuille compteurs et ouvrages
        #
        #=========================================
                        
#Explorer la feuille                   
Desc_statistic = df_compt_ouvr.describe()   #description statistique sommaire des valeurs de la feuille
Desc_statistic.to_excel ("C:/Users/SAWADOIB/OneDrive - LES AGENCES DE L'EAU/Bureau/StageBDLISA_SAWADOGO/AESN/Scripts/Résultats/AED_2019/statistique Compte-ouvrage.xlsx")
Desc_format = df_compt_ouvr.info()       # information globale sur les colonnes, le type de variable, les cellules vides
#Desc_format.to_excel ("C:/Users/SAWADOIB/OneDrive - LES AGENCES DE L'EAU/Bureau/StageBDLISA_SAWADOGO/AESN/Scripts/Résultats/AED_2019/infos_cellules Compte-ouvrage.xlsx")
df_compt_ouvr.dtypes       # donne les différents type de variable dans la feuille
df_compt_ouvr.shape
df_compt_ouvr.index
df_compt_ouvr['Régime Compteur'].unique()

colums_sheet_compt_ouvr = df_compt_ouvr.columns.tolist()     #lister les noms des colonnes de la feuille dans la variable colums_sheet_compt_ouvr
print(f"Nombre de colonnes : {len(colums_sheet_compt_ouvr)}")# afficher le nombre de colonne de la feuille
print("Nom des colonnes:", colums_sheet_compt_ouvr)


df_compt_ouvr.head(10)        # permet d'observer les 10 premières lignes de la table
df_compt_ouvr.tail(5)         # permet d'observer les 5 dernières lignes de la table
df_compt_ouvr.iloc[8000:8005] # observeation des lignes d'indice 8000 à 8004
df_compt_ouvr.iloc[8000]      # observation de la ligne 8000
df_compt_ouvr.iloc[8000,4]    # affiche la valeur ou le contenu de ligne 8000 et colonne 4 de la df


Volume_ouvr = pd.concat([df_compt_ouvr['Année\n'],df_compt_ouvr['Type Dossier'], #Sélectionne et concatène les colonnes désignées utiles dans la df 
                         df_compt_ouvr['DT\n'], df_compt_ouvr['Contribuable'],
                         df_compt_ouvr['N° Compteur'],df_compt_ouvr['ID Compteur'],
                         df_compt_ouvr['Usage'],df_compt_ouvr['Volume\nprélevé\n(m3)'],
                         df_compt_ouvr['Régime Compteur'],df_compt_ouvr['Volume déductible (m3)']],axis=1)

Volume_ouvr.shape
Volume_ouvr.info()
Volume_ouvr.describe()
Volume_ouvr.columns.tolist()

Volume_ouvr = Volume_ouvr.rename(columns={"Année\n": "Année","Type Dossier":"Type de dossier","DT\n":"Direction territoriale",
                        "Volume\nprélevé\n(m3)":"Volume total prélevé(m3)","N° Compteur":"N°Compteur"})
Volume_ouvr.columns.tolist()

Volume_ouvr["Volume total prélevé(m3)"].count
    #Volume par type de dossier 
Volume_ouvr['Type de dossier'].unique()                                         # Affiche les types de dossiers disponibles
RCA = Volume_ouvr[(Volume_ouvr["Type de dossier"]=="RCA")]                      # Selectionne l'ensemble des lignes contenant des dossiers de type RCA
RIR = Volume_ouvr[(Volume_ouvr["Type de dossier"]=="RIR")]
RPC = Volume_ouvr[(Volume_ouvr["Type de dossier"]=="RPC")]
RPI = Volume_ouvr[(Volume_ouvr["Type de dossier"]=="RPI")]

print(f"Nombre de dossier RCA : {len(RCA)}")                                    # Affiche le nombre de dossier de type RCA
print(f"Nombre de dossier RIR {len(RIR)}")
print(f"Nombre de dossier RPC:{len(RPC)}")
print(f"Nombre de dossier RPI:{len(RPI)}")

   #Volume par direction territoriale
Volume_ouvr['Direction territoriale'].unique()                                  # Affiche la liste des DT
DSAM = Volume_ouvr[(Volume_ouvr["Direction territoriale"] == "DSAM")]           # selectionne les données de la DT DSAM
DSAV = Volume_ouvr[(Volume_ouvr["Direction territoriale"] == "DSAV")]
DBN = Volume_ouvr[(Volume_ouvr["Direction territoriale"] == "DBN")]
DSF = Volume_ouvr[(Volume_ouvr["Direction territoriale"] == "DSF")]
DVM = Volume_ouvr[(Volume_ouvr["Direction territoriale"] == "DVM")]
DVO = Volume_ouvr[(Volume_ouvr["Direction territoriale"] == "DVO")]
SIEGE = Volume_ouvr[(Volume_ouvr["Direction territoriale"] == "SIEGE")]

#on peut avoir le nombre dossier ou de contribuable par direction territoriale
#on peut aussi extraire le nombre de type de dossier par direction territoriale

print(f"Nombre de dossier venant de la DSAM : {len(DSAM)}")   #Affiche le nombre de dossier venant de la DSAM
print(f"Nombre de dossier venant de la DSAV : {len(DSAV)}")
print(f"Nombre de dossier venant de la DBN : {len(DBN)}")
print(f"Nombre de dossier venant de la DSF : {len(DSF)}")
print(f"Nombre de dossier venant de la DVM : {len(DVM)}")
print(f"Nombre de dossier venant de la DVO : {len(DVO)}")
print(f"Nombre de dossier venant de la D_courbevoie : {len(SIEGE)}")
DSAM_RCA = DSAM[(DSAM["Type de dossier"]=="RCA")]                              #selectionne les dossiers de la DSAM de type RCA
RCA_DSAM = RCA[(RCA["Direction territoriale"]=="DSAM")]

     # Volumes par usage
Volume_ouvr['Usage'].unique()                                                   # Affiche les type d'usage dispo
Volume_ouvr["Usage"] = Volume_ouvr["Usage"].replace({"Autre usage économique":"Industries",  # regroupe les irrigation en une seule irrigation
                                            "Irrigation gravitaire":"Irrigation",
                                            "Irrigation avec Retenue Collinaire (Calcul)":"Irrigation"})
Volume_ouvr["Type de dossier"] = Volume_ouvr["Type de dossier"].replace({"RPI":"Prélèvement industries",
                                            "RCA":"Prélèvements canaux", "RIR":"Prélèvement irrigation","RPC":"Prélèvement collectivités"})
Volume_ouvr["Direction territoriale"] = Volume_ouvr["Direction territoriale"].replace({"DSAM":"Seine-Amont","DSAV":"Seine-Aval",
                                        "DBN":"Bocages Normands","DVM":"Vallées de Marne","DVO":"Vallées d'Oise","DSF":"Seine Francilienne" })

Volume_ouvr['Usage'].unique()

    #volumes par contribuables
Volume_ouvr['Contribuable'].unique()                                            # Affiche tous les contribuables
Contribuables = Volume_ouvr['Contribuable'].unique()
Volume_ouvr["Contribuable"] = Volume_ouvr["Contribuable"].replace({" VOIES NAVIGABLES DE FRANCE":"VOIES NAVIGABLES DE FRANCE"})
Nombre_Contribuables = len(Contribuables)
print(f"Nombre de contribuables : {Nombre_Contribuables}")       #Affiche le nombre total de contribuables
print("Nom des contribuables:", Contribuables)                   # Affiche la liste des contribuables


    #Afficher les nombres selon les catégories et sous catégories

Volume_ouvr["Type de dossier"].value_counts()                                  # Nombre de dossiers par type de dossier
Volume_ouvr["Direction territoriale"].value_counts()                           # Affiche le nombre de dossier par DT
Volume_ouvr["Usage"].value_counts()                                            # Affiche le nombre dossier par usage

   #calcul des volumes totaux
volume_total_prélevé_avant_imposition = Volume_ouvr['Volume total prélevé(m3)'].sum()
print(f"Volume total d'eau prélevé en 2019 : {volume_total_prélevé_avant_imposition:.2f} m³")

volume_total_déductible = Volume_ouvr['Volume déductible (m3)'].sum()
print(f"Volume total déductible en 2019 : {volume_total_déductible:.2f} m³")   ### opération non pertinente du au manque de données suffisantes

Volume_total_non_déductible = volume_total_prélevé_avant_imposition - volume_total_déductible
print(f"Volume total non déductible en 2019 : {Volume_total_non_déductible:.2f} m³")

Top_contribuables_par_volume = Volume_ouvr.groupby('Contribuable')['Volume total prélevé(m3)'].sum()
print(f"Top 10 des contribuables qui prélèvent le plus : {Top_contribuables_par_volume.nlargest(10)}")

#Top_contribuables_par_volume["Contribuable"] = Top_contribuables_par_volume["Contribuable"].replace({" SOCIETE NORMANDE DE VALORISATION  ENERGETIQUE - S.N.V.E.":"S.N.V.E"})

    #Calculer les volumes déductibles par Type (qui paye le plus parmi les types d'usagers//attention au taux)
volumes_deductible_par_Type_dossier = Volume_ouvr.groupby('Type de dossier')['Volume déductible (m3)'].sum()
print("\nVolumes déductibles par type de dossier :")
print(volumes_deductible_par_Type_dossier)

volumes_deductible_par_Direction_territoriale = Volume_ouvr.groupby('Direction territoriale')['Volume déductible (m3)'].sum()
print("\nVolumes déductibles par direction territoriale :")
print(volumes_deductible_par_Direction_territoriale)

Volume_déductible_par_type_usage = Volume_ouvr.groupby('Usage')['Volume déductible (m3)'].sum()
print("\nVolumes déductibles par usage :")
print(Volume_déductible_par_type_usage)

Volume_déductible_par_type_usage["Irrigation"]

     # calculer volume prélévé avant imposition
volumes_prel_Direction_territoriale = Volume_ouvr.groupby('Direction territoriale')['Volume total prélevé(m3)'].sum()
print("\nVolumes prélevés par direction territoriale :")
print(volumes_prel_Direction_territoriale)

Volumes_prel_Type_dossier = Volume_ouvr.groupby('Type de dossier')['Volume total prélevé(m3)'].sum()
print("\nVolumes prélevés par direction territoriale :")
print(Volumes_prel_Type_dossier)

Volume_prel_sans_imposition_par_type_usage = Volume_ouvr.groupby('Usage')['Volume total prélevé(m3)'].sum()
print("\nVolumes prelevé par usage :")
print(Volume_prel_sans_imposition_par_type_usage)

    #calculer les volumes non déductibles

Volume_non_déductible = Volume_ouvr['Volume total prélevé(m3)'] - Volume_ouvr['Volume déductible (m3)']
type(Volume_non_déductible)
Volume_non_déductible.shape
#on peut concatener les volumes non déductibles avec la df principale pour faire des opérations. Je n'ai pas jugé pertinent
Volume_par_regime = Volume_ouvr.groupby('Régime Compteur')['Volume total prélevé(m3)'].sum()
print("\nVolumes prelevé en fonction du régime compteur :")
print(Volume_par_regime)
#Graphes et visualisation 


# Camembert des volumes par catégories
    #volumes prélevés avant imposition 
Plot_camembert(Volumes_prel_Type_dossier,"Répartition des volumes d'eau prélevés  par type d'usage en 2019")

Plot_camembert(Volume_prel_sans_imposition_par_type_usage, "Répartition des volumes d'eau prélevés par usage en 2019")

Plot_camembert(volumes_prel_Direction_territoriale, "Répartition des volumes d'eau prélevés par DT en 2019")



# histogramme des volumes par catégories
    #histogramme avant imposition

Plot_charts(volumes_prel_Direction_territoriale, "Volumes d'eau prélevés  par direction térritoriale en 2019 sur le bassin Seine-Normandie", "Direction territoriale", "Volume prélevé (m³)", 45)

Plot_charts(Volumes_prel_Type_dossier, "Volume d'eau prélevé par type de prélèvement en 2019 sur le bassin Seine-Normandie", "Type de prélèvement", "Volume d'eau en m³", 0)

Plot_charts(Volume_prel_sans_imposition_par_type_usage, "Volume d'eau prélevé par usage en 2019 sur le bassin Seine-Normandie", "", "", 45)

#Top_contribuables_par_volume.nlargest(10)["Contribuable"] = Top_contribuables_par_volume.nlargest(10)["Contribuable"].replace({"SOCIETE NORMANDE DE VALORISATION  ENERGETIQUE - S.N.V.E.":"S.N.V.E"})
Plot_charts(Top_contribuables_par_volume.nlargest(10), "Top 10 des contribuables par volumes d'eau prélevés", "Contribuables", "Volume m³", 275)


                        #====================================
                        #
                        # script - 3ème sheet :  feuille des points de prélevement
                        #
                        #===================================
      #Explorer la feuille                   
Desc_statistic_feuille3 = df_point_prel.describe()   #description statistique sommaire des valeurs de la feuille
Desc_statistic_feuille3.to_excel ("C:/Users/SAWADOIB/OneDrive - LES AGENCES DE L'EAU/Bureau/StageBDLISA_SAWADOGO/AESN/Scripts/Résultats/AED_2019/statistique_Volume - Point Prélèvement.xlsx")
df_point_prel.info()       # information globale sur les colonnes, le type de variable, les cellules vides
df_point_prel.dtypes       # donne les différents type de variable dans la feuille
df_point_prel.shape

colums_sheet_point_prel = df_point_prel.columns.tolist()     #lister les noms des colonnes de la feuille dans la variable colums_sheet_compt_ouvr
print(f"Nombre de colonnes : {len(colums_sheet_point_prel)}")# afficher le nombre de colonne de la feuille
print("Nom des colonnes:", colums_sheet_point_prel)


df_point_prel.head(10)        # permet d'observer les 10 premières lignes de la table
df_point_prel.tail(5)         # permet d'observer les 5 dernières lignes de la table
df_point_prel.iloc[8000:8005] # observeation des lignes d'indice 8000 à 8004
df_point_prel.iloc[8000]      # observation de la ligne 8000
df_point_prel.iloc[8000,4]    # affiche la valeur ou le contenu de ligne 8000 et colonne 4 de la df
                        
Volume_prel = pd.concat([(df_point_prel['ID Compteur']),(df_point_prel['N° Compteur\n']),(df_point_prel['N° Point de Prélèvement\n']), # permet la selection et la concatenation 
            (df_point_prel['Commune Point de Prélèvement Ouvrage\n']), #des colonnes désignées utiles dans une nouvelle df
            (df_point_prel['Type du Point de Prélèvement\n']), (df_point_prel['Usage\n']), 
            (df_point_prel['Volume\nPrélevé / Pt. Prelèvement\n(m3)\n'])],axis=1)          

        #explorer volume prel
Volume_prel.shape
Volume_prel.info()
Volume_prel.describe()

Volume_prel.columns.tolist()                                                   # Afficher les noms des colonnes de la nouvelle df
Volume_prel = Volume_prel.rename(columns={"N° Point de Prélèvement\n":"Point", "N° Compteur\n":"N°Compteur",
            "Commune Point de Prélèvement Ouvrage\n":"Communes",               #Renommer les noms des colonnes
            "Type du Point de Prélèvement\n":"Type","Usage\n":"Usage",
            "Volume\nPrélevé / Pt. Prelèvement\n(m3)\n":"Volume Prélevé"})
Volume_prel['Usage'].unique()                                                  # afficher les attribut disponibles dans la colonne usage
                                                                               #donc les différents types d'usage



Volume_prel[(Volume_prel["Usage"]=="Irrigation gravitaire")]                   #Selectionne les cellules qui contiennent "Irrigation gravitaire"
Volume_prel[(Volume_prel["Usage"]=="Irrigation avec Retenue Collinaire (Calcul)")]
Volume_prel[(Volume_prel["Usage"]=="Irrigation")]
Volume_prel[(Volume_prel["Usage"]=="Autre usage économique")]
Volume_prel[(Volume_prel["Usage"]=="Eau potable")]
Volume_prel[(Volume_prel["Usage"]=="Refroidissement industriel")]
Volume_prel[(Volume_prel["Usage"]=="Canal")]

Volume_prel["Usage"] = Volume_prel["Usage"].replace({"Autre usage économique":"Industries", # mettre Industries à la place de autre usage éco
                      "Irrigation gravitaire":"Irrigation",                    # mise en place d'un seul attribut Irrigation
                      "Irrigation avec Retenue Collinaire (Calcul)":"Irrigation"})
Volume_prel['Usage'].unique()

Volume_prel.shape
Volume_prel.info()
Volume_prel.describe()

stat=Volume_prel.describe()

Volume_prel['Type'].unique()        # est-ce que les points d'eau ici sont des eaux souterraines?
Goupby = Volume_prel.groupby('Usage')                                          ###
Volume_prel["Type"].value_counts()                                              #affiche le nombre de points par type de prélèvement
Volume_prel["Usage"].value_counts()                                             # Affiche le nombre de points de prélèvement par usage

communes = Volume_prel['Communes'].unique()                                     #lister l'ensemble des communes disponibles
len(communes)                                                                   #Affiche le nombre de commune total
Volume_prel['Communes'].value_counts()                                          # affiche le nombre de point de prélèvement par communes
pourcent = Volume_prel['Communes'].value_counts(normalize=True)*100             # point de prélèvement par commune en pourcentage

      #calculs et opération sur la feuille de calcul des points de prélèvement

#calcul du volume total
volume_total = Volume_prel['Volume Prélevé'].sum()
print(f"Volume total prélevé en 2019 : {volume_total:.2f} m³")


#Calculer les volumes par usage
volumes_par_usage = Volume_prel.groupby('Usage')['Volume Prélevé'].sum()
print("\nVolumes par usage :")
print(volumes_par_usage)

volumes_par_usage["Irrigation"].sum()

#Calculer les volumes par département
volumes_par_communes = Volume_prel.groupby('Communes')['Volume Prélevé'].sum()
print("\nVolumes par Communes :")
print(volumes_par_communes)


#Calculer les volumes par Type
volumes_par_Type = Volume_prel.groupby('Type')['Volume Prélevé'].sum()
print("\nVolumes par type de prélèvement :")
print(volumes_par_Type)


      #Graphes et visualisation 


# Camembert des volumes par usage

Plot_camembert(volumes_par_usage,'Répartition des volumes prélevés par usage en 2019' )

Plot_camembert(volumes_par_Type,'Répartition des volumes par type de prélèvement en 2019' )



#Histogramme des volumes par communes                                      

Plot_charts(volumes_par_communes.nlargest(10), 'Top 10 des communes par volumes prélevés', "Communes", "volume en m³", 90)


#Histogramme des volumes par usage   



                              #=========================================
                              #
                              #script - 4ème sheet: feuille volumes - masse d'eau
                              #
                              #=========================================
                              
                              

#exploration des données sur la feuille des volume-masse d'eau
Desc_statistic_feuille4 = df_masse_eau.describe()   #description statistique sommaire des valeurs de la feuille"""
Desc_statistic_feuille4.to_excel ("C:/Users/SAWADOIB/OneDrive - LES AGENCES DE L'EAU/Bureau/StageBDLISA_SAWADOGO/AESN/Scripts/Résultats/AED_2019/Desc_statistic_feuille4.xlsx")
df_masse_eau.info()       # information globale sur les colonnes, le type de variable, les cellules vides
df_masse_eau.dtypes       # donne les différents type de variable dans la feuille
df_masse_eau.shape


colums_sheet_masse_eau = df_masse_eau.columns.tolist()
print(f"Nombre de colonnes : {len(colums_sheet_masse_eau)}")
print("Nom des colonnes:", colums_sheet_masse_eau)
#df_masse_eau.unique()      # Affiche les différentes données disponibles dans toutes les lignes   dans la colonne


df_masse_eau.head(10)        # permet d'observer les 10 premières lignes de la table
df_masse_eau.tail(5)         # permet d'observer les 5 dernières lignes de la table
df_masse_eau.iloc[8000:8005] # observeation des lignes d'indice 8000 à 8004
df_masse_eau.iloc[100]      # observation de la ligne 100
df_masse_eau.iloc[100,4]    # affiche la valeur ou le contenu de ligne 8000 et colonne 4 de la df

Volume_masse_eau = pd.concat([df_masse_eau["Code Masse d'eau\n"],df_masse_eau["Nom Masse d'eau\n"], #Sélectionne et concatène les colonnes désignées utiles dans la df 
                         df_masse_eau["Type Masse d'eau\n"],df_masse_eau["Nb de points de prélèvement"],
                         df_masse_eau["Total Volume\nPrélevé  (m3)\n"],],axis=1)
Volume_masse_eau = Volume_masse_eau.rename(columns={"Code Masse d'eau\n": "Code masse eau","Nom Masse d'eau\n":"Nom masse eau",
                        "Type Masse d'eau\n":"Type de masse eau","Nb de points de prélèvement":"Nombre de points prélevés",
                        "Total Volume\nPrélevé  (m3)\n":"Volume prélevé(m3)"})


Volume_masse_eau.shape
Volume_masse_eau.info()
Volume_masse_eau.describe()
Volume_masse_eau.columns.tolist()
                                              
Volume_masse_eau["Type de masse eau"].unique()                                 #Afficher les types de masse d'eau disponible
Volume_masse_eau["Type de masse eau"] = Volume_masse_eau["Type de masse eau"].replace({"ME Souterraine niveau": "MESO","ME Bassin versant cours d'eau " : "MESU" })

    #selection des types de masse d'eau
Volume_totale_prel_masse_eau = Volume_masse_eau["Volume prélevé(m3)"].sum()
Volume_masse_eau["Nombre de points prélevés"].sum()
MESO = Volume_masse_eau[Volume_masse_eau["Type de masse eau"]=="MESO"]
print(f"nombre de MESO repertorié : {len(MESO)}")
print(f"Volume total de MESO prélevé :{MESO["Volume prélevé(m3)"].sum()}")
print(f"Nombre total de points prelevés sur les MESO en 2019 :{MESO["Nombre de points prélevés"].sum()}")

MESU = Volume_masse_eau[Volume_masse_eau["Type de masse eau"]=="MESU"]
print(f"Nombre de MESU repertorié en 2019 : {len(MESU)}")
print(f"Volume total de MESU prélevé :{MESU["Volume prélevé(m3)"].sum()}")
print(f"Nombre total de points prélevés sur les eaux superficielles en 2019:{MESU["Nombre de points prélevés"].sum()}")

Volume_prel_par_type_masse_eau = Volume_masse_eau.groupby('Type de masse eau')['Volume prélevé(m3)'].sum()
print(f"Volume total prélevé par type de masse d'eau")
print(Volume_prel_par_type_masse_eau)

Points_prel_par_type_masse_eau = Volume_masse_eau.groupby('Type de masse eau')['Nombre de points prélevés'].sum()
print(f"Nombre de points prélevés par type de masse d'eau:")
print(Points_prel_par_type_masse_eau)

volume_par_masse_eau = Volume_masse_eau.groupby('Nom masse eau')['Volume prélevé(m3)'].sum()
print(f"Volume total prélevé par type de masse d'eau")
print(volume_par_masse_eau.nlargest(10))

 #camembert par type de masse d'eau 
 
Plot_camembert(Volume_prel_par_type_masse_eau, 'Répartition des volumes prélevés par type de masse eau entre 2019 et 2024 sur le bassin de la seine normandie')

Plot_charts(volume_par_masse_eau.nlargest(10), 'Top 10 des masses d\'eau les plus prélevées entre 2019 et 2024 sur le bassin Seine-Normandie', 'Nom masse \'eau', 'Volume prélevé (m³)', 90)

Plot_charts(Top_contribuables_par_volume.nlargest(10), 'Top 10 des contribuables par volumes prélevés entre 2019 et 2024','Contribuables','Volumes prélevés en m3',90)


#================ test visualisation ==================
path2 = 'C:/Users/SAWADOIB/OneDrive - LES AGENCES DE L\'EAU/Bureau/StageBDLISA_SAWADOGO/AESN/Scripts/1volume total annuel prélèvé par usage de 2019 à 2024.xlsx'

dataframe2019_2024 = pd.read_excel(path2)

# Afficher les premières lignes du DataFrame
print("Aperçu des données:")
#print(dataframe2019_2024())

# Définir les colonnes d'usage à visualiser
usages = ["Canal", "Eau potable", "Industries", "Irrigation", "Refroidissement industriel"]

# Créer une figure pour les visualisations
plt.figure(figsize=(12, 8))

# Tracer chaque usage
for usage in usages:
    plt.plot(dataframe2019_2024["Année"], dataframe2019_2024[usage], marker='o', label=usage)
    
    
# Trouver les indices des valeurs max et min
    idx_max = dataframe2019_2024[usage].idxmax()
    idx_min = dataframe2019_2024[usage].idxmin()


# Ajouter flèche pour le max
    plt.annotate("max", xy=(dataframe2019_2024["Année"][idx_max], dataframe2019_2024[usage][idx_max]),
                 xytext=(dataframe2019_2024["Année"][idx_max], dataframe2019_2024[usage][idx_max] + 0.05 * dataframe2019_2024[usage].max()),
                 arrowprops=dict(arrowstyle='->', color='green'))


# Ajouter flèche pour le min
    plt.annotate("min", xy=(dataframe2019_2024["Année"][idx_min], dataframe2019_2024[usage][idx_min]),
                 xytext=(dataframe2019_2024["Année"][idx_min], dataframe2019_2024[usage][idx_min] - 0.05 * dataframe2019_2024[usage].max()),
                 arrowprops=dict(arrowstyle='->', color='red'))


# Ajouter les éléments de mise en forme
plt.title("Volume total annuel prélevé par usage (2019-2023)")
plt.xlabel("Année")
plt.ylabel("Volume prélevé en m³")
plt.grid(True)
plt.gca().xaxis.set_major_locator(ticker.MaxNLocator(integer=True))
plt.tight_layout()

#ajouter légende
plt.legend()
plt.show ()
# Sauvegarder la figure
plt.savefig("visualisation_usages.png")
print("Visualisation enregistrée sous 'visualisation_usages.png'.")


#===========Visualisation volumes totaux=======
file_path = 'C:/Users/SAWADOIB/OneDrive - LES AGENCES DE L\'EAU/Bureau/StageBDLISA_SAWADOGO/AESN/Scripts/2data_Volume totaux de 2019 à 2024.xlsx'

Volume_totaux2019_2024 = pd.read_excel(file_path)


# Renommer les colonnes pour faciliter l'accès
Volume_totaux2019_2024.columns = ["Index", "Année", "Volume"]

# Créer la figure
plt.figure(figsize=(10, 6))
plt.plot(Volume_totaux2019_2024['Année'], Volume_totaux2019_2024['Volume'], marker='o', linestyle='-', color='blue', label='Volume total')

# Ajouter une ligne de tendance (moyenne mobile)
z = Volume_totaux2019_2024['Volume'].rolling(window=2).mean()
plt.plot(Volume_totaux2019_2024['Année'], z, linestyle='--', color='gray', label='Tendance')

# Mise en forme
plt.title("Volume total annuel prélevé (2019–2024)")
plt.xlabel("Année")
plt.ylabel("Volume (m³)")
plt.grid(True)
plt.legend()
plt.gca().xaxis.set_major_locator(ticker.MaxNLocator(integer=True))
plt.tight_layout()
plt.show()

# Sauvegarder le graphique
plt.savefig("volume_total_2019_2024.png")
print("Graphique généré avec succès.")
