from docx import Document
from docx.shared import Pt
from openpyxl import load_workbook
import win32com.client as win32
import os

outlook = win32.Dispatch('outlook.application')

#Configurando o caminho
nome_arquivo_alunos = r'./dados/DadosAlunosEmail.xlsx'

#Abrindo o arquivo
planilha_dados_alunos = load_workbook(nome_arquivo_alunos)

#Selecionando a aba
sheet_selecionada = planilha_dados_alunos['Nomes']

for linha in range(2, len(sheet_selecionada['A']) + 1):

    arquivo_word = Document(r'./dados/Certificado2.docx')
    estilo = arquivo_word.styles['Normal']

    nome_aluno = sheet_selecionada['A%s' % linha].value
    dia = sheet_selecionada['B%s' % linha].value
    mes = sheet_selecionada['C%s' % linha].value
    ano = sheet_selecionada['D%s' % linha].value
    curso = sheet_selecionada['E%s' % linha].value
    instrutor = sheet_selecionada['F%s' % linha].value
    email = sheet_selecionada['G%s' % linha].value

    frase_parte1 = 'Concluiu com sucesso o curso de '
    frase_parte2 = ', com a carga horária de 20 horas, promovido pela escola de Cursos Online '
    frase_montada = f'{frase_parte1} {curso}{frase_parte2} {dia} de {mes} de {ano}.'

    for paragrafo in arquivo_word.paragraphs:

        if '@nome' in paragrafo.text:
            paragrafo.text = nome_aluno
            fonte = estilo.font
            fonte.name = 'Callibri (Corpo)'
            fonte.size = Pt(24)

        if 'Dezembro' in paragrafo.text:
            paragrafo.text = frase_montada
            fonte = estilo.font
            fonte.name = 'Callibri (Corpo)'
            fonte.size = Pt(24)

        if 'Instrutor' in paragrafo.text:
            paragrafo.text = instrutor + ' - Instrutor'
            fonte = estilo.font
            fonte.name = 'Callibri (Corpo)'
            fonte.size = Pt(24)


    nome_aluno_tratado = nome_aluno.replace(" ", "_")

    caminho_certificado = os.path.abspath(f'./certificados/{nome_aluno_tratado}.docx')
    arquivo_word.save(caminho_certificado)

    email_item = outlook.CreateItem(0)
    email_item.To = email
    email_item.Subject = 'Certificado ' + nome_aluno
    email_item.HTMLBody = f"""
        <p>Boa noite {nome_aluno}. </p>
        <p>Segue seu <b>certificado</b> </p>
        <p>Atenciosamente </p>
    """
    #Adicionando o certificado em anexo
    email_item.Attachments.Add(caminho_certificado)

    #cria e salva como draft
    email_item.save() 