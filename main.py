# Pegar os dados da planilha
import openpyxl
from PIL import Image, ImageDraw, ImageFont

#Abrir a planilha
workbook_alunos = openpyxl.load_workbook('planilha_alunos.xlsx')
sheet_alunos = workbook_alunos['Sheet1']

#Extrair dados da planilha
for indice, linha in enumerate(sheet_alunos.iter_rows(min_row=2)):

    # Cada célula que contém a info que precisamos

    nome_curso = linha[0].value #Nome do curso
    nome_participante = linha[1].value #Nome do participante
    tipo_participacao = linha[2].value #Tipo de participação
    data_inicio = linha[3].value #Data de início
    data_final = linha[4].value #Data final
    carga_horaria = linha[5].value #Carga horária
    data_emissao = linha[6].value #Data de emissão
    
    # Transferir os dados da planilha para a imagem do certificado
    # Defenir fonte a ser usada
    fonte_nome = ImageFont.truetype('./tahomabd.ttf', 90)
    fonte_geral = ImageFont.truetype('./tahoma.ttf', 80)
    fonte_data = ImageFont.truetype('./tahoma.ttf', 55)

    image = Image.open('./certificado_padrao.jpg')
    desenhar = ImageDraw.Draw(image)

    desenhar.text((1020,827), nome_participante, fill='black', font= fonte_nome)
    desenhar.text((1060,950), nome_curso, fill='black', font= fonte_geral)
    desenhar.text((1435,1065), tipo_participacao, fill='black', font= fonte_geral)
    desenhar.text((1480,1182), str(f'{carga_horaria} Horas'), fill='black', font= fonte_geral)

    desenhar.text((750, 1770), data_inicio, fill='blue', font= fonte_data)
    desenhar.text((750, 1930), data_final, fill='blue', font= fonte_data)

    desenhar.text((2220, 1930), data_emissao, fill='blue', font= fonte_data)


    image.save(f'./Certificados/{indice} {nome_participante} certificados.png')


