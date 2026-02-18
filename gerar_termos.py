from docxtpl import DocxTemplate
import pandas as pd
from datetime import datetime
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CSV_INPUT = os.path.join(BASE_DIR, "dados", "input.csv")
MODELO_DOCX = os.path.join(BASE_DIR, "modelo", "Termo - ENTREGA.docx")
PASTA_SAIDA = os.path.join(BASE_DIR, "saida")

os.makedirs(PASTA_SAIDA, exist_ok=True)

df = pd.read_csv(CSV_INPUT)

grupos = df.groupby(["NOME", "MATRICULA", "E-MAIL", "OS", "CARGO", "SERIE"])

for dados_funcionario, grupo in grupos:

    nome, matricula, email, os_num, cargo, serie = dados_funcionario

    equipamentos_lista = "\n".join(grupo["TIPO_EQUIPAMENTO"].tolist())

    doc = DocxTemplate(MODELO_DOCX)

    contexto = {
        "nome": nome,
        "matricula": matricula,
        "email": email,
        "os": os_num,
        "cargo": cargo,
        "equipamentos": equipamentos_lista,
        "data": datetime.now().strftime("%d/%m/%Y"),
        "serie": serie,
    }

    doc.render(contexto)

    nome_arquivo = os.path.join(PASTA_SAIDA, f"TERMO_{nome}.docx")
    doc.save(nome_arquivo)

print("Termos gerados com sucesso!")