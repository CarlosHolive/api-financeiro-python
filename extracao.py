from openpyxl import load_workbook
from functools import reduce
import csv


caminho_arquivo = 'C:\\Users\\Henrique\\Documents\\cursos\\analista de dados\\tarefas\\tarefa 1\\dados_financeiros.xlsx'


planilhas = load_workbook(caminho_arquivo)
planilha = planilhas.active

id = []

cabecalho = next(planilha.values)
indice_id = cabecalho.index('id')
indice_sexo = cabecalho.index('sexo')
indice_idade = cabecalho.index('idade')
indice_default = cabecalho.index('default')
indice_estado_civil = cabecalho.index('estado_civil')


filtrados = filter(
    lambda linha: (linha[indice_default] == 1) and (linha[indice_estado_civil] == 'solteiro'), planilha.values
)
valores_filtrados = list(map(lambda linha: [linha[indice_id], linha[indice_sexo], linha[indice_idade]], filtrados))

print(valores_filtrados)
                         
with open('./credito.csv', mode='w', encoding='utf-8', newline='') as arquivo:
    escritor = csv.writer(arquivo, delimiter=',')
    escritor.writerow(['id', 'sexo', 'idade'])
    escritor.writerows(valores_filtrados)