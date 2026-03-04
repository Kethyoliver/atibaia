import pandas as pd
from lxml import etree

# Namespaces oficiais do seu XSD 
NS_LCL = "http://www.tce.sp.gov.br/audesp/xml/listaclassificacao"
NS_GEN = "http://www.tce.sp.gov.br/audesp/xml/generico"
NS_AP  = "http://www.tce.sp.gov.br/audesp/xml/atospessoal"

ns_map = {'lcl': NS_LCL, 'gen': NS_GEN, 'ap': NS_AP}

def gerar_xml():
    try:
        # 1. Carregar Excel
        caminho_excel = "base_banca.xlsx"
        df = pd.read_excel(caminho_excel)
        
        print("Colunas encontradas no seu Excel:", df.columns.tolist())

        # AJUSTE AQUI: Substitua pelos nomes exatos que aparecerem no print acima
        COL_CARGO = 'CargoFuncaoEdital'  # Se no print aparecer 'Cargo', mude aqui
        COL_CPF   = 'cpfClassificado'
        COL_NOME  = 'nomeClassificado'
        COL_POS   = 'ordemClassificacao'

        # 2. Criar Elemento Raiz (ListaClassificacao) [cite: 10]
        root = etree.Element(f"{{{NS_LCL}}}ListaClassificacao", nsmap=ns_map)

        # Tags iniciais obrigatórias [cite: 10]
        etree.SubElement(root, f"{{{NS_LCL}}}Descritor")
        etree.SubElement(root, f"{{{NS_LCL}}}TipoProcessoSelecao").text = "1"
        etree.SubElement(root, f"{{{NS_LCL}}}IdentificacaoProcessoSelecao")

        # Bloco Classificacao [cite: 7]
        classificacao = etree.SubElement(root, f"{{{NS_LCL}}}Classificacao")

        # Dados da Classificacao (DadosClassificacao_t) [cite: 8]
        dados_class = etree.SubElement(classificacao, f"{{{NS_LCL}}}DadosClassificacao")
        # Preenche com o valor da coluna de cargo da primeira linha [cite: 8]
        etree.SubElement(dados_class, f"{{{NS_LCL}}}CargoFuncaoEdital").text = str(df[COL_CARGO].iloc[0])
        etree.SubElement(dados_class, f"{{{NS_LCL}}}dataAtoHomologacaoConcurso").text = "2026-02-25"
        etree.SubElement(dados_class, f"{{{NS_LCL}}}dataValidadeInicial").text = "2026-02-25"
        etree.SubElement(dados_class, f"{{{NS_LCL}}}cpfResponsavelHomologacao").text = "12345678901"
        etree.SubElement(dados_class, f"{{{NS_LCL}}}codigoCargoResponsavelHomologacao").text = "500"

        # Bloco Classificados (Classificados_t) [cite: 9]
        classificados_node = etree.SubElement(classificacao, f"{{{NS_LCL}}}Classificados")

        for _, row in df.iterrows():
            candidato = etree.SubElement(classificados_node, f"{{{NS_LCL}}}Classificado")
            
            # CPF (Formatado com 11 dígitos) [cite: 9]
            cpf_limpo = ''.join(filter(str.isdigit, str(row[COL_CPF])))
            etree.SubElement(candidato, f"{{{NS_LCL}}}cpfClassificado").text = cpf_limpo.zfill(11)
            
            # Nome [cite: 9]
            etree.SubElement(candidato, f"{{{NS_LCL}}}nomeClassificado").text = str(row[COL_NOME]).strip().upper()
            
            # Ordem de Classificação [cite: 9]
            etree.SubElement(candidato, f"{{{NS_LCL}}}ordemClassificacao").text = str(int(row[COL_POS]))

        # 3. Salvar (ISO-8859-1 conforme o XSD) 
        tree = etree.ElementTree(root)
        tree.write("LISTA_CLASSIFICACAO_FINAL.xml", 
                   pretty_print=True, 
                   xml_declaration=True, 
                   encoding="ISO-8859-1")
        print("\nSucesso! Arquivo 'LISTA_CLASSIFICACAO_FINAL.xml' gerado com êxito.")

    except KeyError as e:
        print(f"\nERRO: A coluna {e} não foi encontrada. Verifique os nomes acima e ajuste no código.")
    except Exception as e:
        print(f"\nOcorreu um erro inesperado: {e}")

if __name__ == "__main__":
    gerar_xml()