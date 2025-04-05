import pandas as pd
import sqlite3

estrutura_pd1 = pd.read_excel('Estrutura_Produtos_30_01_2025.xls')
estrutura_pd2 = pd.read_excel('Estrutura_Produtos_30_01_20252.xls')

media_kanban_df = pd.read_excel('Média Kanban Key.xlsx')

conn = sqlite3.connect('banco.db')
cursor = conn.cursor()
estrutura_concatenada = pd.concat([estrutura_pd1, estrutura_pd2])

colunas_peso = ["Pes.Bruto", "Pes.Bruto.1", "Pes.Bruto.2", "Pes.Bruto.3","Qtde","Qtde.1","Qtde.2","Qtde.3"]

for col in colunas_peso:
    estrutura_concatenada[col] = estrutura_concatenada[col].astype(str).str.replace(",", ".").astype(float)

colunas_peso = ["Média arredondada"]

for col in colunas_peso:
    media_kanban_df[col] = media_kanban_df[col].astype(str).str.replace(",", ".").astype(float)


estrutura_concatenada.to_sql('estrutura_produtos', conn, if_exists='replace', index=False)

media_kanban_df.to_sql('media_kanban', conn, if_exists='replace', index=False)

query = """
SELECT
  ep."Código do Produto",
  ep."Descrição do produto",
  ep."Grupo N1",
  ep."Código N1",
  ep."Qtde",
  ep."Descrição N1",
  ep."Grupo N2",
  ep."Código N2",
  ep."Qtde.1",
  ep."Descrição N2",
  ep."Grupo N3",
  ep."Código N3",
  ep."Qtde.2",
  ep."Descrição N3",
  ep."Grupo N4",
  ep."Código N4",
  ep."Qtde.3",
  ep."Descrição N4",
  mk."Média arredondada"
FROM 
  estrutura_produtos ep
INNER JOIN
  media_kanban mk
ON
  ep."Código do Produto" = mk.Codigo
"""

cursor.execute(query)
dados = cursor.fetchall()


nova_lista = []

for linha in dados:
    lista = {
        "Produto": linha[0],
        "DescricaoProduto": linha[1],
        "GrupoN1": linha[2],
        "CodigoN1": linha[3],
        "QtdN1": linha[4],
        "DescricaoN1": linha[5],
        "GrupoN2": linha[6],
        "CodigoN2": linha[7],
        "QtdN2": linha[8],
        "DescricaoN2": linha[9],
        "GrupoN3": linha[10],
        "CodigoN3": linha[11],
        "QtdN3": linha[12],
        "DescricaoN3": linha[13],
        "GrupoN4": linha[14],
        "CodigoN4": linha[15],
        "QtdN4": linha[16],
        "DescricaoN4": linha[17],
        "MediaArredondada": linha[18],
        "media_kanban1": (linha[18] or 0) * (linha[4] or 0),
        "media_kanban2": (linha[18] or 0) * (linha[8] or 0),
        "media_kanban3": (linha[18] or 0) * (linha[12] or 0),
        "media_kanban4": (linha[18] or 0) * (linha[16] or 0),
    }
    grupos = [1]
    codigos = [1247]
    if linha[2] in grupos or linha[6] in grupos or linha[10] in grupos or linha[14] in grupos:
        if linha[3] in codigos or linha[7] in codigos or linha[11] in codigos or linha[15] in codigos:
            
    
            nova_lista.append(lista)

df_resultado = pd.DataFrame(nova_lista)

df_resultado["concatenado"] = df_resultado["Produto"].astype(str) + df_resultado["GrupoN1"].astype(str) + df_resultado["CodigoN1"].astype(str) + df_resultado["GrupoN2"].astype(str) + df_resultado["CodigoN2"].astype(str) + df_resultado["GrupoN3"].astype(str) + df_resultado["CodigoN3"].astype(str) + df_resultado["GrupoN4"].astype(str) + df_resultado["CodigoN4"].astype(str)

df_resultado = df_resultado.drop_duplicates(subset='concatenado')

try:
    
    df_resultado.to_excel('dados.xlsx', index=False)
    print("Arquivo Excel gerado com sucesso!")
except Exception as e:
    print(f"Erro ao executar consulta: {e}")
    

conn.close()
