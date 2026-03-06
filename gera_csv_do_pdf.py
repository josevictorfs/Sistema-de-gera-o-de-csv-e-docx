import re
import csv
import pandas as pd
import unicodedata
from PyPDF2 import PdfReader
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH


# ===============================
# EXTRAIR NOMES + RM DO PDF
# ===============================
def extrair_nomes_de_pdf(caminho_pdf):
    leitor = PdfReader(caminho_pdf)
    texto = ""

    for pagina in leitor.pages:
        texto += pagina.extract_text() + "\n"

    linhas = texto.splitlines()
    alunos = []

    for linha in linhas:
        linha = linha.strip()

        # Nome em CAIXA ALTA
        if re.match(r'^[A-ZÁÉÍÓÚÃÕÂÊÎÔÛÇ ]{5,}$', linha):
            nome = ' '.join(linha.split())
            rm = ""

            # Procurar RM na mesma linha (6 a 8 números)
            rm_match = re.search(r'\b\d{6,8}\b', linha)
            if rm_match:
                rm = rm_match.group()

            alunos.append((nome, rm))

    print(f"✅ {len(alunos)} alunos extraídos do PDF.")
    return alunos


# ===============================
# GERAR CSV
# ===============================
def remover_acentos(texto):
    return ''.join(
        c for c in unicodedata.normalize('NFD', texto)
        if unicodedata.category(c) != 'Mn'
    )

def gerar_csv(nomes_com_rm, turma, unidade, dominio="ananerieducacao.com.br"):
    caminho_csv = f"usuarios_{turma}.csv"

    with open(caminho_csv, mode='w', newline='', encoding='utf-8') as arquivo:
        writer = csv.writer(arquivo)

        writer.writerow([
            "First Name",
            "Last Name [Required]",
            "Email Address [Required]",
            "Password [Required]",
            "Org Unit Path [Required]",
            "Change Password at Next Sign-In"
        ])

        for nome, rm in nomes_com_rm:
            nome = nome.strip().title()
            partes = nome.split()

            if len(partes) >= 2:
                first_name = partes[0]
                last_name = " ".join(partes[1:])
            else:
                first_name = partes[0]
                last_name = partes[0]  # evita erro no Google

            # Email sem acento
            nome_email = remover_acentos(nome.replace(" ", "")).lower()
            email = f"aluno.{nome_email}@{dominio}"

            writer.writerow([
                first_name,
                last_name,
                email,
                "ananeri123",
                unidade,
                "True"
            ])

    print("✅ CSV gerado corretamente no padrão Google.")
    return caminho_csv


# ===============================
# GERAR WORD
# ===============================

def gerar_word_do_csv(caminho_csv, caminho_word, caminho_imagem = "Imagem1.png", nomes_com_rm=None):

    df = pd.read_csv(caminho_csv)
    doc = Document()

    alunos_por_pagina = 4
    total = len(df)
    indice = 0

    while indice < total:

        tabela = doc.add_table(rows=2, cols=2)

        for linha in range(2):
            for coluna in range(2):

                if indice >= total:
                    break

                row = df.iloc[indice]

                nome = f"{row['First Name']} {row['Last Name [Required]']}"
                email = row['Email Address [Required]']
                senha = row['Password [Required]']
                

                rm = ""
                if nomes_com_rm and indice < len(nomes_com_rm):
                    dado = nomes_com_rm[indice]
                    if isinstance(dado, tuple):
                        rm = dado[1]

                celula = tabela.rows[linha].cells[coluna]
                run = celula.add_paragraph().add_run()
                run.add_picture(caminho_imagem, width=Inches(2.5))

                p = celula.add_paragraph(f"Nome: {nome}")
                celula.add_paragraph(f"Acesso ao Google Sala de Aula: ------------")
                celula.add_paragraph(f"Email: {email}")
                celula.add_paragraph(f"Senha: {senha}")
                celula.add_paragraph(f"Galileu: ")  # linha em branco
                celula.add_paragraph(f"Senha Galileu: Senha123@ ")  # linha em branco
                celula.add_paragraph(f"Acesso ao WIFI: --------------- ")
                celula.add_paragraph(f"RM: {rm}")
                celula.add_paragraph(f"Senha: CPF")

                

                indice += 1

        if indice < total:
            doc.add_page_break()

    doc.save(caminho_word)

    print(f"✅ Word gerado: {caminho_word}")