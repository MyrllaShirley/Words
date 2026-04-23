import pandas as pd
from docx import Document
import os
import re

def limpar_nome_arquivo(nome):
    return re.sub(r'[\\/*?:"<>|]', "", str(nome))

def gerar_documentos_com_timbrado():
    # O arquivo 'modelo.docx' deve ser o seu papel timbrado já com as tags escritas
    arquivo_excel = 'dados.xlsx'
    arquivo_modelo = 'modelo.docx' 
    pasta_saida = 'documentos_finalizados'

    if not os.path.exists(pasta_saida):
        os.makedirs(pasta_saida)

    try:
        df = pd.read_excel(arquivo_excel)
        
        for index, linha in df.iterrows():
            nome_paciente = str(linha['Nome']).strip()
            
            # Carrega o modelo (isso preserva cabeçalho, imagens e assinaturas)
            doc = Document(arquivo_modelo)

            dados = {
                "{{NOME}}": nome_paciente,
                "{{SOLICITANTE}}": str(linha['Solicitante']),
                "{{DATA}}": str(linha['Data'])
            }

            # Substituição no corpo do texto (onde costuma ficar o laudo/relatório)
            for paragrafo in doc.paragraphs:
                for tag, valor in dados.items():
                    if tag in paragrafo.text:
                        # Mantém a formatação original do parágrafo ao substituir
                        paragrafo.text = paragrafo.text.replace(tag, valor)

            # Se as tags estiverem dentro de tabelas, o código abaixo trata:
            for tabela in doc.tables:
                for linha_tab in tabela.rows:
                    for celula in linha_tab.cells:
                        for paragrafo_celula in celula.paragraphs:
                            for tag, valor in dados.items():
                                if tag in paragrafo_celula.text:
                                    paragrafo_celula.text = paragrafo_celula.text.replace(tag, valor)

            # Salva o arquivo com o nome do paciente preservando o layout
            nome_seguro = limpar_nome_arquivo(nome_paciente)
            doc.save(f"{pasta_saida}/{nome_seguro}.docx")
            print(f"✅ Documento timbrado gerado: {nome_seguro}.docx")

    except Exception as e:
        print(f"❌ Erro: {e}")

if __name__ == "__main__":
    gerar_documentos_com_timbrado()
