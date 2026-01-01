import xlwings as xw
import pandas as pd
import functions_excel as fx
import os
import matplotlib.pyplot as plt

##################DATA IMPORT AND PREPARATION#####################################
file="C:/Users/luizs/OneDrive/Documentos/python_excel/xlwings_test.xlsm"
wb = xw.Book(file)

ws = wb.sheets['Base']
tb = ws.tables
data_df = ws.tables['data'].range.options(pd.DataFrame, header=1, index=False).value



### GENERAL VARIABLE INSPECTION AND CLASSIFICATION#####################################


#remove columns that are not needed
data_df = data_df.drop(columns=['ID'])

Var_Classification_table = wb.sheets['Var_Classification'].tables['Var_Classification'].range.options(pd.DataFrame, header=1, index=False).value

### sort Var_Classification_table
Var_Classification_table = Var_Classification_table.sort_values(by=['Quali x Quanti', 'Binária x Não Binária xx Contínua x Discreta', 'Cardinalidade'],
                                     ascending=[True, True, False])
Var_Classification_table.reset_index(drop=True, inplace=True)


#set up VBA environment
bas_file_path = os.path.abspath("functions.bas")
del_module = "Module1"
wb.api.VBProject.VBComponents.Remove(wb.api.VBProject.VBComponents(del_module))
wb.api.VBProject.VBComponents.Import(bas_file_path)



##################QUALITATIVE UNIVARIATE EXPLORATORY ANALYSIS#####################################

### filer quali variables 
quali_vars = Var_Classification_table.loc[Var_Classification_table['Quali x Quanti'] == 'Qualitativas', 'Variável'].to_list()
### create count tables for each quali variable as dict of dataframes 
quali_df_tables = fx.create_count_tables_no_index(data_df, quali_vars)
### reorder rows in tables of nbin quali hierarc
### reorder rows in tables of nbin quali hierarc
quali_df_tables["Frequência de Viagens"] = quali_df_tables["Frequência de Viagens"].reindex(["Não viaja", "Viaja raramente", "Viaja frequentemente"])

quali_df_tables["Formação"] = quali_df_tables["Formação"].reindex(\
["Ensino Médio", "Ensino Técnico", "Ensino Superior", "Mestrado", "Doutorado"])

quali_df_tables["E-Sat"] = quali_df_tables["E-Sat"].reindex(\
["Muito Alto", "Alto", "Médio", "Baixo"])

quali_df_tables["Estado_Civil"] = quali_df_tables["Estado_Civil"].reindex(\
["Solteiro", "Casado", "Divorciado"])

quali_df_tables["Equilibrio_de_Vida"] = quali_df_tables["Equilibrio_de_Vida"].reindex(\
["Ruim", "Bom", "Muito bom", "Excelente"])  


### add percentages and cumulative percentages
fx.add_percentages(quali_df_tables)

### write tables to excel
fx.write_table_grid_xlwings(quali_df_tables, "Análise_Exploratória_Quali")

### delete the sheet after writing the tables
#del_sheets = wb.sheets["Análise_Exploratória_Quali"]
#del_sheets.delete()


### prepare criteria for macro
#Var_Classification_table.keys()
var_q_df = Var_Classification_table[(Var_Classification_table['Quali x Quanti'] == "Qualitativas")]
my_criteria = var_q_df['Variável'].tolist()
#my_criteria = ["Gênero", "Estado_Civil", "Formação", "Faz_hora_extras?"]  # Example criteria
#mask = (var_q_df['Binária x Não Binária xx Contínua x Discreta'] == "Binárias") & \
#         (var_q_df['Cardinalidade'] == "Sem Hierarquia")
#mask = var_q_df['Binária x Não Binária xx Contínua x Discreta'] == "Binárias"
#mask = var_q_df['Cardinalidade'] == "Passíveis de Hierarquia"
#my_criteria = var_q_df.loc[mask, 'Variável'].tolist()

## Run the macro with the criteria
my_macro = wb.macro('BuildCharts')
my_macro(my_criteria)



### QUA