__all__ = ["framadate2excel",]


from pathlib import Path
from tkinter import filedialog
from tkinter import messagebox
import os

import pandas as pd

import ctg.ctggui.guiglobals as gg

import ctg.ctggui 
import ctg.ctgfuncts as ctgf

def find_id(x):
    nom_prenom = x['Nom participant']+' '+x['Prénom participant']
    id = ctgf.ctg_count_participation.search_name(nom_list1, nom_list2, id_list, ctgf.ctg_count_participation.correct_name(nom_prenom)) 
    return id 

def framadate2excel(ctg_path,year):    
    
    effectif = ctg.ctgfuncts.EffectifCtg(year,Path(ctg_path))
    
    deffectif = effectif.effectif_tot
    deffectif = deffectif[['N° Licencié', 'Nom','Prénom','N° Tél', 'N° Portable', 'E-mail',
           ]]
    nom_list1 = (deffectif['Nom']+' '+deffectif['Prénom']).tolist()
    nom_list2 = (deffectif['Prénom']+' '+deffectif['Nom']).tolist()
    id_list = deffectif['N° Licencié'].tolist()
 
    filename = filedialog.askopenfilename(initialdir = Path.home() / Path('Downloads'),
                                         title = "Select a File",
                                         filetypes = [("csv files","*.csv")])
                                                       
    input_file = Path.home() / Path('Downloads') / Path(filename)
    df = pd.read_csv(input_file)
    df.rename(columns={'Unnamed: 0': 'nom_prenom',}, inplace=True)
    
    info = {}
            
    for nom_prenom in df['nom_prenom']:
       
        id = ctgf.ctg_count_participation.search_name(nom_list1, nom_list2, id_list, ctgf.ctg_count_participation.correct_name(nom_prenom))
       
        if id != 0:
            dh = deffectif.query('`N° Licencié`==@id')
            dh = dh.fillna('')
            dh['N° Tél']= dh['N° Tél'].apply(ctg.ctgfuncts.ctg_tools.normalize_num_tel)
            dh['N° Portable']= dh['N° Portable'].apply(ctg.ctgfuncts.ctg_tools.normalize_num_tel)
           
            info[nom_prenom] = dh.iloc[0].tolist()
    
    dh = pd.DataFrame.from_dict(info).T
    dh['nom_prenom'] = dh.index
    dh.to_excel(r'c:\users\franc\Temp\spy.xlsx')
    dh.columns = ['ID','Nom','Prenom','Tel1','Tel2','E-mail','nom_prenom',]
    df = dh.merge(df,left_on='nom_prenom', right_on='nom_prenom')
    
    df = df.drop('nom_prenom', axis=1)
    df = df.fillna('Non')
    
    root, extension = os.path.splitext(input_file)
    output_filename = root + '.xlsx'
    df.to_excel(output_filename,index=None)
    messagebox.showinfo("showinfo", f"Votre fichiers est: {output_filename}")