from openpyxl import load_workbook
import json


caminho_arquivo = 'C:\\Users\\Henrique\\Documents\\cursos\\analista de dados\\tarefas\\tarefa 1\\dados_financeiros.xlsx'

planilhas = load_workbook(caminho_arquivo)

# Exibir o nome da planilha ativa
abas = planilhas.sheetnames
print('Abas encontradas:')
for aba in abas:
    print(aba)

planilha = planilhas['credito']

cabecalho = next(planilha.values)
indice_escolaridade = cabecalho.index('escolaridade')
indice_tipo_cartao = cabecalho.index('tipo_cartao')
indice_default = cabecalho.index('default')
indice_estado_civil = cabecalho.index('estado_civil')

linhas = list(planilha.values)[1:]

filtrados = list(filter(
    lambda linha: linha[indice_default] == 1 and linha[indice_estado_civil] == 'solteiro', linhas
))

tipo_cartao = list(set(map(lambda linha: linha[indice_tipo_cartao], filtrados)))
escolaridade = list(set(map(lambda linha: linha[indice_escolaridade] , filtrados)))

credito = {
    'tipo_cartao': tipo_cartao,
    'escolaridade': escolaridade
}

credito_json = json.dumps(credito, indent=4)
print(credito_json)