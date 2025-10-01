from docx import Document

import win32com.client
import os

# app = Flask(__name__)

# Perguntar o nome e CPF ao usuário
nome_usuario = input("Por favor, insira o nome: ")
cpf_usuario = input("Por favor, insira o CPF: ")

# Perguntar se o usuário deseja inserir a data de admissão e o registro
perguntar_data = input("Você deseja inserir a data de admissão e o registro? (sim/não): ").strip().lower()
if perguntar_data == "sim":
    data_admissao = input("Por favor, insira a data de admissão (dd/mm/aaaa): ")
    registro = input("Por favor, insira o número do registro: ")
else:
    # Definir valores padrão se o usuário não quiser inserir
    data_admissao = "01/01/2000"  # Exemplo de valor padrão
    registro = "000000"  # Exemplo de valor padrão

print("--------------------------------------------------------------------")
print("-----------------------Aguarde alguns segundos----------------------")
print("--------------------------------------------------------------------")

diretorio_base = "C:\\MAQUINA GERADORA DE CERTIFICADOS"  
diretorio_pdf = f"C:\\Certificados Colaboradores\\{nome_usuario}"  # Diretório para salvar PDFs
os.makedirs(diretorio_pdf, exist_ok=True)  # Cria o diretório se não existir

# Referências para substituição
referencias = {
    "xxxxxx": nome_usuario,
    "yyyyyyyyyy": cpf_usuario,
    "zzzzzzzzzzzzzzzzz": "",  # Nome do mês
    "cc": "",  # Dia
    "aa": "",  # Mês
    "mmmm": "2024",
    "ooo": "",  # referência dia +1
    "kkk": data_admissao.split("/")[0],  # Dia da data de admissão
    "lll": data_admissao.split("/")[1],  # Mês da data de admissão
    "nnnnn": data_admissao.split("/")[2],  # Ano da data de admissão
    "qqqqqq": registro  # registro
}

# Definir o nome do mês por extenso
def definir_nome_mes(mes):
    meses = {
        "01": "Janeiro",
        "02": "Fevereiro",
        "03": "Março",
        "04": "Abril",
        "05": "Maio",
        "06": "Junho",
        "07": "Julho",
        "08": "Agosto",
        "09": "Setembro",
        "10": "Outubro",
        "11": "Novembro",
        "12": "Dezembro"
    }
    return meses.get(mes, "")

# Função para substituir texto em parágrafos, tabelas, rodapés e cabeçalhos
def substituir_texto(documento, referencias):
    alguma_substituicao = True
    while alguma_substituicao:
        alguma_substituicao = False
        # Substituir em parágrafos
        for paragrafo in documento.paragraphs:
            for codigo, valor in referencias.items():
                if codigo in paragrafo.text:
                    for run in paragrafo.runs:
                        if codigo in run.text:
                            run.text = run.text.replace(codigo, valor)
                            alguma_substituicao = True

        # Substituir em tabelas
        for tabela in documento.tables:
            for linha in tabela.rows:
                for celula in linha.cells:
                    for codigo, valor in referencias.items():
                        for paragrafo in celula.paragraphs:
                            if codigo in paragrafo.text:
                                for run in paragrafo.runs:
                                    if codigo in run.text:
                                        run.text = run.text.replace(codigo, valor)
                                        alguma_substituicao = True

        # Substituir em rodapés
        for secao in documento.sections:
            for rodape in secao.footer.paragraphs:
                for codigo, valor in referencias.items():
                    if codigo in rodape.text:
                        for run in rodape.runs:
                            if codigo in run.text:
                                run.text = run.text.replace(codigo, valor)
                                alguma_substituicao = True

        # Substituir em cabeçalhos
        for secao in documento.sections:
            for cabecalho in secao.header.paragraphs:
                for codigo, valor in referencias.items():
                    if codigo in cabecalho.text:
                        for run in cabecalho.runs:
                            if codigo in run.text:
                                run.text = run.text.replace(codigo, valor)
                                alguma_substituicao = True

# Inicializar o Word Application
word = win32com.client.Dispatch("Word.Application")
word.Visible = False  # Não mostrar a janela do Word

# Listar todas as pastas de meses no diretório base
for mes in os.listdir(diretorio_base):
    caminho_mes = os.path.join(diretorio_base, mes)
    if os.path.isdir(caminho_mes) and mes in [f"{i:02d}" for i in range(1, 13)]:
        nome_mes = definir_nome_mes(mes)
        for dia in os.listdir(caminho_mes):
            caminho_dia = os.path.join(caminho_mes, dia)
            if os.path.isdir(caminho_dia):
                arquivos_docx = [f for f in os.listdir(caminho_dia) if f.endswith(".docx") and not f.startswith("~$")]
                
                # Mostrar todos os arquivos encontrados
                if arquivos_docx:
                    print(f"Arquivos encontrados na pasta {caminho_dia}:")
                    for arquivo in arquivos_docx:
                        print(f" - {arquivo}")
                else:
                    print(f"Nenhum arquivo .docx encontrado na pasta {caminho_dia}.")
                
                for nome_arquivo in arquivos_docx:
                    caminho_arquivo = os.path.join(caminho_dia, nome_arquivo)
                    if not os.path.exists(caminho_arquivo):
                        continue
                    
                    try:
                        # Definir o dia e o mês nas referências
                        referencias["zzzzzzzzzzzzzzzzz"] = nome_mes
                        referencias["cc"] = dia
                        referencias["aa"] = mes  # Adicionando o mês
                        
                        # Calcular a nova data (cc + 1)
                        dia_atual = int(dia)
                        nova_data = dia_atual + 1
                        referencias["ooo"] = str(nova_data).zfill(2)  # Adiciona zero à esquerda se necessário
                        
                        # Processar o documento com python-docx
                        doc_temp = Document(caminho_arquivo)
                        substituir_texto(doc_temp, referencias)
                        
                        # Salvar o documento com as alterações
                        caminho_docx_modificado = os.path.join(caminho_dia, f"modificado_{nome_arquivo}")
                        doc_temp.save(caminho_docx_modificado)
                        
                        # Abrir o documento modificado e converter para PDF usando pywin32
                        doc = word.Documents.Open(os.path.abspath(caminho_docx_modificado))
                        nome_pdf = f"{os.path.splitext(nome_arquivo)[0]}_{nome_usuario}.pdf"  
                        pdf_caminho_arquivo = os.path.join(diretorio_pdf, nome_pdf)  
                        
                        doc.SaveAs(os.path.abspath(pdf_caminho_arquivo), FileFormat=17)  # 17 é o formato PDF
                        doc.Close(False)
                        os.remove(caminho_docx_modificado)
                        
                        print(f"Arquivo .docx modificado salvo em: {caminho_docx_modificado}")
                        print(f"Arquivo PDF salvo em: {pdf_caminho_arquivo}")
                    except Exception as e:
                        print(f"Erro ao processar o arquivo {nome_arquivo}: {e}")

# Fechar o Word Application após o loop
word.Quit()
print("Processamento concluído.")
