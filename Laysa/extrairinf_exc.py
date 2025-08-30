import pandas as pd
from docx import Document
from docx.shared import Pt
import os

def criar_documento(arquivo_excel):
    # Nome fixo para o relatório
    arquivo_saida = "Relatorio.docx"

    # Carregar abas sem cabeçalho fixo
    abas = pd.read_excel(arquivo_excel, sheet_name=None, header=None)

    # Criar documento Word
    doc = Document()

    # Fonte padrão
    estilo = doc.styles["Normal"]
    fonte = estilo.font
    fonte.name = "Calibri"
    fonte.size = Pt(11)

    # Página inicial
    doc.add_heading("📊 Relatório Contábil", level=0)
    doc.add_paragraph(f"Fonte dos dados: {os.path.basename(arquivo_excel)}")
    doc.add_paragraph("")

    # Função auxiliar para adicionar tabelas
    def adicionar_tabela(doc, df):
        df = df.dropna(how="all", axis=1)  # remover colunas vazias
        df = df.dropna(how="all", axis=0)  # remover linhas vazias
        if df.empty:
            return

        tabela = doc.add_table(rows=1, cols=len(df.columns))
        tabela.style = "Light List Accent 1"

        # Cabeçalho
        hdr_cells = tabela.rows[0].cells
        for i, coluna in enumerate(df.columns):
            hdr_cells[i].text = str(coluna)

        # Linhas
        for _, linha in df.iterrows():
            row_cells = tabela.add_row().cells
            for i, valor in enumerate(linha):
                row_cells[i].text = str(valor) if pd.notna(valor) else ""
        doc.add_paragraph("")

    # Processar abas
    for nome_aba, dados in abas.items():
        doc.add_heading(nome_aba, level=1)

        # Procurar blocos (linhas que parecem títulos)
        for idx, row in dados.iterrows():
            valores = [str(v) for v in row if pd.notna(v)]
            if not valores:
                continue

            if any(palavra in valores[0].upper() 
                   for palavra in ["EXERCÍCIO", "BALANCETE", "BALANÇO", "DRE", "RAZONETE", "DIÁRIO"]):
                doc.add_heading(valores[0], level=2)
                continue

        # Adicionar tabela geral
        try:
            dados.columns = [f"Col_{i}" if "Unnamed" in str(c) else str(c) for i, c in enumerate(dados.iloc[0])]
            df_limpo = dados[1:].reset_index(drop=True)
            adicionar_tabela(doc, df_limpo)
        except Exception:
            pass

    # Salvar documento
    doc.save(arquivo_saida)
    print(f"✅ Relatório gerado: {arquivo_saida}")

if __name__ == "__main__":
    criar_documento("atividade.xlsx")
