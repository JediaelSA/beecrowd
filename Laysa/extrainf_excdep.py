import pandas as pd
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def set_cell_border(cell, border_size=4, border_color="000000"):
    """Define bordas para uma célula da tabela"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    
    # Define bordas
    for border_name in ['top', 'left', 'bottom', 'right']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), str(border_size))
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), border_color)
        
        tcBorders = tcPr.first_child_found_or_add('w:tcBorders')
        tcBorders.append(border)

def formatar_tabela(tabela):
    """Formata a tabela com estilo melhorado"""
    # Estilo da tabela
    tabela.style = "Table Grid"
    
    # Formatar cabeçalho
    for cell in tabela.rows[0].cells:
        paragraph = cell.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.runs[0]
        run.font.bold = True
        run.font.size = Pt(11)
        run.font.color.rgb = RGBColor(0, 0, 0)  # Preto
        set_cell_border(cell, 8, "000000")
    
    # Formatar células de dados
    for row in tabela.rows[1:]:
        for cell in row.cells:
            set_cell_border(cell, 4, "000000")
            for paragraph in cell.paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

def gerar_relatorio_melhorado():
    # Nome do arquivo Excel
    arquivo_excel = "atividade.xlsx"

    # Carregar todas as abas do Excel em um dicionário
    abas = pd.read_excel(arquivo_excel, sheet_name=None, engine='openpyxl')

    # Criar documento Word com formatação melhorada
    documento = Document()
    
    # Configurar margens
    sections = documento.sections
    for section in sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)

    # Título principal
    titulo = documento.add_heading('RELATÓRIO ORGANIZADO', level=0)
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    titulo_run = titulo.runs[0]
    titulo_run.font.size = Pt(16)
    titulo_run.font.bold = True
    titulo_run.font.color.rgb = RGBColor(0, 0, 0)  # Preto
    
    documento.add_paragraph()  # Espaço

    for nome_aba, dados in abas.items():
        # Adicionar título com o nome da aba
        titulo_aba = documento.add_heading(nome_aba, level=1)
        titulo_aba_run = titulo_aba.runs[0]
        titulo_aba_run.font.size = Pt(14)
        titulo_aba_run.font.color.rgb = RGBColor(46, 116, 181)  # Azul escuro (2E74B5 em RGB)
        titulo_aba_run.font.bold = True
        
        # Remover colunas "Unnamed" se existirem
        dados = dados.loc[:, ~dados.columns.str.contains("^Unnamed", na=False)]
        
        # Verificar se há dados
        if dados.empty:
            documento.add_paragraph("Nenhum dado disponível nesta aba.", style='Intense Quote')
            documento.add_paragraph()
            continue
        
        # Adicionar informações sobre a tabela
        info_aba = documento.add_paragraph()
        info_run = info_aba.add_run(f"Total de linhas: ")
        info_run.bold = True
        info_aba.add_run(f"{len(dados)}")
        info_aba.add_run(" | ")
        info_run2 = info_aba.add_run(f"Total de colunas: ")
        info_run2.bold = True
        info_aba.add_run(f"{len(dados.columns)}")
        
        # Adicionar tabela no Word
        tabela = documento.add_table(rows=1, cols=len(dados.columns))
        
        # Cabeçalho
        hdr_cells = tabela.rows[0].cells
        for i, coluna in enumerate(dados.columns):
            hdr_cells[i].text = str(coluna)
        
        # Linhas da tabela
        for _, linha in dados.iterrows():
            row_cells = tabela.add_row().cells
            for i, valor in enumerate(linha):
                # Formatar valores None/NaN
                if pd.isna(valor):
                    text = ""
                elif isinstance(valor, float):
                    text = f"{valor:.2f}"  # Formatar números decimais
                else:
                    text = str(valor)
                row_cells[i].text = text
        
        # Aplicar formatação à tabela
        formatar_tabela(tabela)
        
        # Adicionar espaço entre seções
        documento.add_paragraph()
        documento.add_paragraph("-" * 50)  # Linha separadora
        documento.add_paragraph()

    # Rodapé com informações
    documento.add_paragraph()
    rodape = documento.add_paragraph()
    rodape.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rodape_run = rodape.add_run("Relatório gerado automaticamente em ")
    rodape_run.italic = True
    rodape_run.font.color.rgb = RGBColor(128, 128, 128)  # Cinza
    rodape_run2 = rodape.add_run(pd.Timestamp.now().strftime("%d/%m/%Y %H:%M"))
    rodape_run2.italic = True
    rodape_run2.font.color.rgb = RGBColor(128, 128, 128)  # Cinza

    # Salvar arquivo Word
    nome_arquivo = "Relatorio_Organizado_Formatado.docx"
    documento.save(nome_arquivo)
    print(f"✅ Relatório formatado gerado com sucesso: {nome_arquivo}")
    print("📊 Características do documento:")
    print(f"   - Total de abas processadas: {len(abas)}")
    
    # Estatísticas adicionais
    total_linhas = sum(len(dados) for dados in abas.values())
    total_colunas = sum(len(dados.columns) for dados in abas.values())
    print(f"   - Total de linhas: {total_linhas}")
    print(f"   - Total de colunas: {total_colunas}")

if __name__ == "__main__":
    gerar_relatorio_melhorado()