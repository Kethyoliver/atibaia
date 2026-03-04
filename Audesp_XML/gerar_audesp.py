import pandas as pd
from lxml import etree
import os

# Namespaces oficiais AUDESP 2026
NS_CPE = "http://www.tce.sp.gov.br/audesp/xml/concursopublicoefetivo"
NS_LCL = "http://www.tce.sp.gov.br/audesp/xml/listaclassificacao"
NS_GEN = "http://www.tce.sp.gov.br/audesp/xml/generico"
NS_AP  = "http://www.tce.sp.gov.br/audesp/xml/atospessoal"

ns_map = {'cpe': NS_CPE, 'lcl': NS_LCL, 'gen': NS_GEN, 'ap': NS_AP}


def converter():
    arquivo_excel = "base_banca.xlsx"
    
    if not os.path.exists(arquivo_excel):
        print(f"ERRO: O arquivo '{arquivo_excel}' nao encontrado!")
        return

    try:
        df = pd.read_excel(arquivo_excel)
        root = etree.Element(f"{{{NS_CPE}}}ConcursoPublicoEfetivo", nsmap=ns_map)

        # 1. Descritor
        etree.SubElement(root, f"{{{NS_CPE}}}Descritor")

        # 2. Identificacao
        etree.SubElement(root, f"{{{NS_CPE}}}IdentificacaoConcursoPublicoEfetivo")

        # 3. Dados do Concurso
        dados_conc = etree.SubElement(root, f"{{{NS_CPE}}}DadosConcursoPublicoEfetivo")
        etree.SubElement(dados_conc, f"{{{NS_CPE}}}pctVagasEspeciaisAfro").text = "20.00"
        etree.SubElement(dados_conc, f"{{{NS_CPE}}}pctVagasEspeciaisDef").text = "5.00"
        etree.SubElement(dados_conc, f"{{{NS_CPE}}}codigoFatorArredondamento").text = "1"
        etree.SubElement(dados_conc, f"{{{NS_CPE}}}prazoValidadeInicial").text = "P2Y"

        # 4. Lista de Cargos
        lista_cargos = etree.SubElement(root, f"{{{NS_CPE}}}ListaCargos")
        cargos_unicos = df.drop_duplicates(subset=['CargoFuncaoEdital'])
        for _, row_cargo in cargos_unicos.iterrows():
            c_node = etree.SubElement(lista_cargos, f"{{{NS_CPE}}}Cargo")
            etree.SubElement(c_node, f"{{{NS_CPE}}}CargoEdital").text = str(row_cargo['CargoFuncaoEdital'])
            etree.SubElement(c_node, f"{{{NS_CPE}}}permiteAtribPontoTitulo").text = "1"
            etree.SubElement(c_node, f"{{{NS_CPE}}}numVagasCargoFuncao").text = str(int(row_cargo['numVagasCargoFuncao']))

        # 5. Classificação
        classificacao_root = etree.SubElement(root, f"{{{NS_CPE}}}Classificacao")
        primeira_linha = df.iloc[0]
        dados_class = etree.SubElement(classificacao_root, f"{{{NS_LCL}}}DadosClassificacao")
        etree.SubElement(dados_class, f"{{{NS_LCL}}}CargoFuncaoEdital").text = str(primeira_linha['CargoFuncaoEdital'])
        etree.SubElement(dados_class, f"{{{NS_LCL}}}dataAtoHomologacaoConcurso").text = str(primeira_linha['dataAtoHomologacaoConcurso']).split(' ')[0]
        etree.SubElement(dados_class, f"{{{NS_LCL}}}dataValidadeInicial").text = str(primeira_linha['dataValidadeInicial']).split(' ')[0]
        etree.SubElement(dados_class, f"{{{NS_LCL}}}cpfResponsavelHomologacao").text = str(primeira_linha['cpfResponsavelHomologacao']).zfill(11)
        etree.SubElement(dados_class, f"{{{NS_LCL}}}codigoCargoResponsavelHomologacao").text = str(primeira_linha['codigoCargoResponsavelHomologacao'])

        # Lista de Classificados
        classificados_node = etree.SubElement(classificacao_root, f"{{{NS_LCL}}}Classificados")
        for _, row in df.iterrows():
            c_node = etree.SubElement(classificados_node, f"{{{NS_LCL}}}Classificado")
            
            # CPF
            cpf_limpo = ''.join(filter(str.isdigit, str(row['cpfClassificado'])))
            etree.SubElement(c_node, f"{{{NS_LCL}}}cpfClassificado").text = cpf_limpo.zfill(11)
            
            # Nome
            etree.SubElement(c_node, f"{{{NS_LCL}}}nomeClassificado").text = str(row['nomeClassificado']).upper().strip()
            
            # Ordem
            etree.SubElement(c_node, f"{{{NS_LCL}}}ordemClassificacao").text = str(int(row['ordemClassificacao']))
            
            # TRATAMENTO DO GRUPO ESPECIAL (Ignora 'AC' ou textos, aceita apenas números)
            valor_grupo = str(row['codigoTipoGrupoEspecial']).strip()
            if valor_grupo.isdigit():
                etree.SubElement(c_node, f"{{{NS_LCL}}}codigoTipoGrupoEspecial").text = valor_grupo

        # Salvar o XML final
        tree = etree.ElementTree(root)
        tree.write("BD_ATIBAIA_0125.xml", pretty_print=True, xml_declaration=True, encoding="ISO-8859-1")
        
        print("\n" + "="*40)
        print("ARQUIVO GERADO COM SUCESSO!")
        print("Nome: BD_ATIBAIA_0125.xml")
        print("="*40)

    except Exception as e:
        print(f"ERRO DE PROCESSAMENTO: {e}")

if __name__ == "__main__":
    converter()