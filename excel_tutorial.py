import pandas as pd
import numpy as np
import openpyxl
import functions_excel as fx
import pprint


##################DATA IMPORT AND PREPARATION#####################################
file_name = "test_code_quali.xlsx"
sheet_name = "Base"
df = pd.read_excel(file_name, sheet_name=sheet_name)
print(df.head())
df.info()
df.columns = df.columns.str.replace('_', ' ')



##################VARIABLE CLASSIFICATION#####################################

### quant x quali ; hierarchical ; binary x non binary ; discrete x continuous ###

# create meta df through dictionary
cols = df.columns.to_list()
meta = {c: (None, None, None) for c in cols}

meta["ID"] = ("qt", "nh", "d")
meta["Funcionário deixou a empresa"] = ("ql", "h", "bin")
meta["Idade"]= ("qt", "h", "c")
meta["Frequência de Viagens"]= ("ql", "h", "nbin")
meta["Distância do trabalho"]= ("qt", "nh", "c")
meta["Formação"]= ("ql", "h", "nbin")
meta["E-Sat"]= ("ql", "h", "nbin")
meta["Gênero"]= ("ql", "nh", "bin")
meta["Estado Civil"]= ("ql", "h", "nbin")
meta["Salário"]= ("qt", "h", "c")
meta["Qte Empresas Trabalhadas"]= ("qt", "nh", "d")
meta["Faz hora extras?"]= ("ql", "nh", "bin")
meta["Perc de aumento"]= ("qt", "nh", "c")
meta["Qte ações da empresa"]= ("qt", "h", "d")
meta["Tempo de carreira"]= ("qt", "h", "c")
meta["Horas de treinamento"]= ("qt", "h", "c")
meta["Equilibrio de Vida"]= ("ql", "h", "nbin")
meta["Tempo de empresa"]= ("qt", "h", "c")
meta["Anos no mesmo cargo"]= ("qt", "h", "c")
meta["Anos desde a ultima promocao"]= ("qt", "h", "c")
meta["Anos com o mesmo chefe"]= ("qt", "h", "c")
     
meta_df = pd.DataFrame.from_dict(meta, orient='index', columns=['quant x quali', 'Hierarquizavel', 'discreta/continua x binaria/não binaria'])
meta_df.index.name = "var"
meta_df.reset_index(inplace=True)

### sort meta_df
meta_df_sorted = meta_df.sort_values(by=['quant x quali', 'discreta/continua x binaria/não binaria', 'Hierarquizavel'],
                                     ascending=[True, True, False])
meta_df_sorted.reset_index(drop=True, inplace=True)



####### "BACK OFFICE" OPERATIONS ##############################

### get info about existing tables in the workbook
tables_in_wb = fx.get_tables_info_as_df(file_name)
#print(tables_in_wb)

### refresh the tables index sheet
fx.rebuild_tables_index(file_name)

### delete sheets and tables in corresponding sheets
#del_list = tables_in_wb["sheet"].unique().tolist()[3:4]
#fx.delete_tables_and_sheets(file_name, del_list)

### write/append classification table to excel as df
fx.build_tables_in_sheet_from_df(file_name, "Var_Classification", "Var_Classification", meta_df_sorted)

### export dict of tables to excel 
#fx.write_tables_to_excel_grid_abort_if_table_exists(quali_df_tables, file_name, "Análise_Exploratória_Quali")


##################QUALITATIVE EXPLORATORY ANALYSIS#####################################

### filer quali variables 
quali_vars = meta_df_sorted.loc[meta_df_sorted['quant x quali'] == 'ql', 'var'].to_list()

### create count tables for each quali variable as dict of dataframes 
quali_df_tables = fx.create_count_tables_no_index(df, quali_vars) 
quali_df_tables.keys()

### reorder rows in tables of nbin quali hierarc
quali_df_tables["Frequência de Viagens"] = quali_df_tables["Frequência " \
"de Viagens"].reindex(["Não viaja", "Viaja raramente", "Viaja frequentemente"])

quali_df_tables["Formação"] = quali_df_tables["Formação"].reindex(\
["Ensino Médio", "Ensino Técnico", "Ensino Superior", "Mestrado", "Doutorado"])

quali_df_tables["E-Sat"] = quali_df_tables["E-Sat"].reindex(\
["Baixo", "Médio", "Alto", "Muito Alto"])

quali_df_tables["Estado Civil"] = quali_df_tables["Estado Civil"].reindex(\
["Solteiro", "Casado", "Divorciado"])

quali_df_tables["Equilibrio de Vida"] = quali_df_tables["Equilibrio de Vida"].reindex(\
["Ruim", "Bom", "Muito bom", "Excelente"])  


### add percentages and cumulative percentages
fx.add_percentages(quali_df_tables)

fx.write_tables_to_excel_grid_abort_if_table_exists(quali_df_tables, file_name, "Análise_Exploratória_Quali")

################QUANITATIVE EXPLORATORY ANALYSIS#####################################






