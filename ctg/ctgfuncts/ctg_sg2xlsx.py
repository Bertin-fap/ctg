_all_ = ["sg2xlsx",
        "synthese_finance"]

from pathlib import Path
import datetime
from tkinter import messagebox
import math
import glob
import os
import re
import shutil
from functools import reduce

import pandas as pd
import numpy as np

import ctg.ctggui.guiglobals as gg

def sg2xlsx():
    global n,last_solde
    f = lambda x: '' if x == '' else float(x.replace(',','.').replace(' ',''))
    
    def numerotation(row):
        global n,last_solde
        if row['Date'] == '':
            return ''
        else:
            n += 1
            return n

    def solde(row):
        global n,last_solde
        if row['Débit'] == '' and row['Crédit'] == '':
            return ''
        elif row['Débit'] == '':
            if isinstance(row['Crédit'],float):
                last_solde = last_solde + row['Crédit']
            else:   
                last_solde = last_solde + float(row['Crédit'].replace(',','.').replace(' ',''))
            return last_solde
        if isinstance(row['Débit'],float):
            last_solde = last_solde + row['Débit']
        else:
            last_solde = last_solde + float(row['Débit'].replace(',','.').replace(' ',''))
        return last_solde

    def get_solde_initial(year,compte):
        print('----compte-----',compte)
        if compte == 'courant':
            root = root_finance / Path(str(year-1))  / Path(r"COMPTABILITE-COURANTE")
        else:
            root = root_finance / Path(str(year-1))  / Path(r"COMPTABILITE-SEJOUR")
        
        file = root / Path(f"CTG-Compta-{str(year-1)}.xlsx")
        df = pd.read_excel(file,
                          sheet_name=f"Ecritures{str(year-1)}")

        solde_list =  [x for x in df["Solde"].tolist() if not math.isnan(x)]
        solde_initial = solde_list[-1]

        return solde_initial
        

    def read_file_finance_ctg(year,solde_initial,root):
        
        df = pd.read_excel(root / Path(f"CTG-Compta-{str(year)}.xlsx"),
                          sheet_name=f"Ecritures{str(year)}")
        if len(df)>0:
            df = df.fillna('')
            
            n = max([x for x in df["Numéro"] if x != ''])
            df["Date SG"] = df["Date SG"].apply(lambda x: x.strftime("%d/%m/%Y") if isinstance(x, datetime.date) else x)
            
            date_list = [datetime.datetime.strptime(x,'%d/%m/%Y') for x in df["Date SG"].tolist() if x != '']
            last_date = date_list[-1]
    
            credit_list = [x.replace(',','.').replace(' ','') if isinstance(x,str) else x for x in df["Credit"].tolist()]
            credit_list = [float(x) for x in credit_list if x != '']
    
            debit_list = [x.replace(',','.').replace(' ','') if isinstance(x,str) else x for x in df["Debit"].tolist()]
            debit_list = [float(x) for x in debit_list if x != '']
            last_solde = solde_initial + sum(credit_list) + sum(debit_list)
        else:
            last_solde = solde_initial
            n = 0
            last_date = datetime.datetime(int(year)-1,1,1)

        return n,last_date, last_solde

    def read_file_sg(list_of_files):
        #root_sg = root / Path(r"4_SOCIETE-GENERALE")
        #list_of_files = glob.glob(f'{str(root_sg)}/*.csv')
        if len(list_of_files) == 0:
            messagebox.showinfo("showinfo", 'Pas de fichiers SG détectés')
            df = None
            date_solde_sg = None
            solde_sg = None
            return df,date_solde_sg,solde_sg
            
        file_sg = max(list_of_files, key=os.path.getctime)
        file_path = root / Path(file_sg)
        df = pd.read_csv(file_path,skiprows=6,delimiter=';',decimal =',')
        df = df.fillna('')

        with open(file_path, 'r') as file:
            lines = file.readlines()
            
        if "FR76 3000 3009 8400 0372 8116 557" in lines[1]:
            compte = "voyages"
        elif "FR76 3000 3010 0100 0372 7204 017" in lines[1]:
            compte = "courant"
        else:
            compte = ""
        pattern = r'\d{2}/\d{2}/\d{4}'
        date_solde = re.findall(pattern, lines[3])
        date_solde_sg = datetime.datetime.strptime(date_solde[0],'%d/%m/%Y') 
        
        pattern = r'[\d\s,]{2,14}'
        solde = re.findall(pattern, lines[4])
        solde_sg = float(solde[0].replace(' ','').replace(',','.'))
        return df,date_solde_sg,solde_sg,compte
        
    def move_file_sg(year):
        path_telechargement = Path.home() / Path('Downloads')

        files = [path_telechargement / Path(x) for x in os.listdir(path_telechargement) if re.search('\d{6}-\d{16}\.csv',x)]
        return files
        
    def write_dataframe(df,file):
        
        df = df.fillna('')
        idx = []
        txt_list = []
        for i,t in enumerate(df['Date'].tolist()):  
            if t != '':  idx.append(i)
        indices = idx[1:]
        input = df["Nature de l'opération"].tolist()
        output = []
        reduce(lambda x, y: output.append(input[x:y]) or y, indices + [len(input)], 0)
        output = ["\u000A".join(chunk) for chunk in output]
        df = df.drop(df[df['Date'] == ''].index)
        df["Nature de l'opération"] = output
        print(df)
        
        with pd.ExcelWriter(file, engine='xlsxwriter') as writer:
            df.to_excel(writer, sheet_name='Sheet1')
            workbook  = writer.book
            worksheet = writer.sheets['Sheet1']
            cell_format = workbook.add_format({'text_wrap': True})
            worksheet.set_column('A:Z', cell_format=cell_format)
        
    global n,last_solde
    now = datetime.datetime.now()
    year = now.year
    month = now.month
    if month == 11 or month == 12:
        year = year + 1
    
    root_finance = Path.home() / Path(gg.nextcloud) / Path(r"BASE_FINANCES_CTG")
    root = root_finance / Path(str(year))  / Path(r"COMPTABILITE-COURANTE")
    
    list_of_files = move_file_sg(year)

    df,date_solde_sg,solde_sg,compte = read_file_sg(list_of_files)
    
    if compte == 'courant':
        root = root_finance / Path(str(year))  / Path(r"COMPTABILITE-COURANTE")
    else:
        root = root_finance / Path(str(year))  / Path(r"COMPTABILITE-SEJOUR")
    
    solde_initial = get_solde_initial(year,compte)
    n,last_date,last_solde = read_file_finance_ctg(year,solde_initial,root)
    print(root,last_solde)
    if len(df["Date"]) == 0:
        messagebox.showinfo("showinfo", 'pas de  mouvements bancaires détectés')
        return
        
    date_sg_max = max([datetime.datetime.strptime(x,'%d/%m/%Y') for x in df["Date"].tolist() if x != '' ])
    df['Date_']= df['Date'].apply(lambda x: datetime.datetime.strptime(x,'%d/%m/%Y') if x != '' else date_sg_max)
    
    df = df.query('Date_>@last_date')
    if len(df)==0:
        messagebox.showinfo("showinfo", 'pas de nouveaux mouvements bancaires détectés')
        return
    df['Code CTG']=[""]*len(df)
    df['Code CTG affiné']=[""]*len(df)
    df['Solde'] = df.apply(solde,axis=1)
    df['Objet'] = [""]*len(df)
    df['Numero'] = df.apply(numerotation,axis=1)
    df['pj'] = ''
    
    
    
    numero_dep = min([x for x in df['Numero'] if x !=''])
    indice_dep = np.where(df["Numero"] == numero_dep)[0][0]
    df = df[indice_dep:]

    m_list = []
    for idx, date in enumerate(df['Date']):
        if idx == 0: 
            m_list.append(int(date.split('/')[1]))
        elif date == '':
            m_list.append(m_list[idx-1])
        else:
            m_list.append(int(date.split('/')[1]))
    df['m'] = m_list 
    
    df = df[['Numero',
            'Code CTG',
            'Code CTG affiné',
            'Date',
            "Nature de l'opération",
            'Débit',
            'Crédit',
            'pj',
            'Solde',
            'Objet',
            'm']]
    file = root / Path("SG.xlsx")
    write_dataframe(df,file)
    #try:
    #    df.to_excel(file,index=None)
    #except PermissionError:
    #    txt = "Le fichier SG.xlsx ouvert, fermer ce fichier et recommancer"
    #    messagebox.showinfo("showinfo", txt)
    #    return
        
        
    erreur_solde = round(solde_sg - [x for x in df['Solde'].tolist() if x != ''][-1],2)
    
    txt = f"votre fichier est disponible sous : {str(file)}\n"
    txt = txt + f"l'erreur sur lesolde est de : {erreur_solde} €"
    messagebox.showinfo("showinfo", txt)
 
def synthese_finance(year,month,variable_compte) :
    
    def normalize_number(x):
        if isinstance(x,str): 
            return float(x.replace(',','.').replace(' ',''))
        return float(x)
        
    def filter_next_search(data, target):
        result = next(filter(lambda tup: target in tup, data), None)
        return result
    year = int(year)
    month = int(month)
    if month == 11 or month == 12:
        year = year + 1   
        
    root_finance = Path.home() / Path(gg.nextcloud) / Path(r"BASE_FINANCES_CTG")
    if variable_compte=="courant":
        root_finance = root_finance / Path(str(year))  / Path(r"COMPTABILITE-COURANTE")
    else:
        root_finance = root_finance / Path(str(year))  / Path(r"COMPTABILITE-SEJOUR")
    file = root_finance / Path(f'CTG-Compta-{str(year)}.xlsx')
    
    df = pd.read_excel(file,sheet_name=f"Ecritures{str(year)}")
    df = df[df['Numéro'].notna()]
    df = df[['Code CTG', 'Code CTG affiné','Credit', 'Debit']] 
    df = df.fillna(0)
    df.Debit = df.Debit.apply(normalize_number )
    df.Credit = df.Credit.apply(normalize_number)                      
    dg = df.pivot_table(index=['Code CTG','Code CTG affiné'],aggfunc="sum",margins= True)
    dg["Somme"] = dg['Credit'] + dg['Debit']
    
    dg['Total']=''
    l = dg.index.tolist()

    for k,v in dg.groupby('Code CTG')['Somme'].sum().to_dict().items():
    
        result = filter_next_search(l, k)
        dg.loc[result,'Total']=v
    
    file = root_finance / Path(f'Synthese-Compta-{str(year)}.xlsx')
    try:
        dg.to_excel(file)
    except PermissionError:
        txt = "Le fichier Synthese-Compta-{str(year)}.xlsx ouvert, fermer ce fichier et recommancer"
        messagebox.showinfo("showinfo", txt)
        return
    
    txt = f"votre fichier est disponible sous : {str(file)}\n"
    messagebox.showinfo("showinfo", txt)