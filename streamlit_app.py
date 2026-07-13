import os
import glob
import re
import pypdf
import pandas as pd

def extrair_dados_relatorio(pdf_path):
    """
    Abre um relatório em PDF, extrai os metadados principais e verifica
    as assinaturas da Área 10.
    """
    with open(pdf_path, 'rb') as f:
        reader = pypdf.PdfReader(f)
        total_paginas = len(reader.pages)

        if total_paginas == 0:
            return None

        # Página 1 contém os metadados cadastrais principais
        p1_text = reader.pages[0].extract_text()

        # Última página contém as assinaturas (Área 10)
        ultima_pagina = reader.pages[-1]
        p_ultima_text = ultima_pagina.extract_text()

        dados = {}

        # 1. ID do Relatório (Extrai os números após o #)
        id_match = re.search(r'#(\d+)', p1_text)
        dados['ID do Relatório'] = id_match.group(1) if id_match else "Não encontrado"

        # 2. Checklist
        checklist_match = re.search(r'(CQO-\d+-\d+-\d+\s*-\s*[^\n]+)', p1_text)
        dados['Checklist'] = checklist_match.group(1).strip() if checklist_match else "Não encontrado"

        # 3. Trecho
        trecho_match = re.search(r'Trecho:\s*([^\n]+)', p1_text)
        dados['Trecho'] = trecho_match.group(1).strip() if trecho_match else "Não encontrado"

        # 4. Estaca
        estaca_match = re.search(r'Estaca:\s*([^\n]+)', p1_text)
        dados['Estaca'] = estaca_match.group(1).strip() if estaca_match else "Não encontrado"

        # 5. Faixa
        faixa_match = re.search(r'Faixa:\s*([^\n]+)', p1_text)
        dados['Faixa'] = faixa_match.group(1).strip() if faixa_match else "Não encontrado"

        # 6. Camada
        camada_match = re.search(r'Camada:\s*([^\n]+)', p1_text)
        dados['Camada'] = camada_match.group(1).strip() if camada_match else "Não encontrado"

        # 7. Inconformidades
        inconf_match = re.search(r'inconformidades\s+(\d+)', p1_text, re.IGNORECASE)
        dados['Inconformidades'] = inconf_match.group(1) if inconf_match else "0"

        # 8. Análise e Validação da Área 10 (Assinaturas)
        fisc_match = re.search(r'Fiscalização:\s*\n?([^\n]+)', p_ultima_text)
        enc_match = re.search(r'Encarregado:\s*\n?([^\n]+)', p_ultima_text)
        tec_match = re.search(r'Técnico de Qualidade:\s*\n?([^\n]+)', p_ultima_text)
        eng_match = re.search(r'Engenheiro da Qualidade:\s*\n?([^\n]+)', p_ultima_text)

        # Verifica se existem objetos de imagem (assinaturas digitadas/manuais) na última página
        contem_imagens = len(ultima_pagina.images) > 0

        # Aplicação das regras de assinatura com base no texto extraído e na presença de imagens
        dados['Área 10 - Fiscalização'] = (fisc_match.group(1).strip() if fisc_match else "") + \
            (" — Não possui assinatura a mão" if "Adobe Sig" in p_ultima_text else " — Verificado")

        dados['Área 10 - Encarregado'] = (enc_match.group(1).strip() if enc_match else "") + \
            (" — Possui assinatura a mão" if contem_imagens else " — Não possui assinatura a mão")

        dados['Área 10 - Técnico de Qualidade'] = (tec_match.group(1).strip() if tec_match else "") + \
            (" — Possui assinatura a mão" if contem_imagens else " — Não possui assinatura a mão")

        dados['Área 10 - Engenheiro da Qualidade'] = (eng_match.group(1).strip() if eng_match else "") + \
            (" — Possui assinatura a mão" if contem_imagens else " — Não possui assinatura a mão")

        return dados

def processar_pasta_de_relatorios(caminho_pasta, arquivo_saida="consolidado_relatorios.xlsx"):
    """
    Varre a pasta de destino, processa individualmente cada PDF e exporta para Excel.
    """
    padrao = os.path.join(caminho_pasta, "*.pdf")
    lista_ficheiros = glob.glob(padrao)

    if not lista_ficheiros:
        print(f"Nenhum arquivo PDF encontrado na pasta: {caminho_pasta}")
        return

    registos = []
    print(f"Iniciando o processamento de {len(lista_ficheiros)} arquivos...")

    for caminho_pdf in lista_ficheiros:
        nome_arquivo = os.path.basename(caminho_pdf)
        try:
            resultado = extrair_dados_relatorio(caminho_pdf)
            if resultado:
                registos.append(resultado)
                print(f"Sucesso: {nome_arquivo}")
        except Exception as e:
            print(f"Erro ao processar o arquivo {nome_arquivo}: {str(e)}")

    # Criação do DataFrame e exportação final para Excel
    df = pd.DataFrame(registos)
    df.to_excel(arquivo_saida, index=False)
    print(f"\nProcessamento concluído com sucesso! Planilha gerada em: {arquivo_saida}")

if __name__ == "__main__":
    # COLOQUE AQUI O CAMINHO PARA A SUA PASTA DE RELATÓRIOS
    PASTA_DOS_PDFS = "/content/relatorios"
    processar_pasta_de_relatorios(PASTA_DOS_PDFS, arquivo_saida="/content/consolidado.xlsx")