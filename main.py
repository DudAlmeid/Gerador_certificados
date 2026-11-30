
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# ADICIONA BORDA

def adicionar_borda(documento):

    secao = documento.sections[0]

    bordas = OxmlElement("w:pgBorders")
    bordas.set(qn("w:offsetFrom"), "page")

    for lado in ["top", "left", "bottom", "right"]:

        borda = OxmlElement(f"w:{lado}")

        borda.set(qn("w:val"), "double")
        borda.set(qn("w:sz"), "12")
        borda.set(qn("w:space"), "18")
        borda.set(qn("w:color"), "B08D45")

        bordas.append(borda)

    secao._sectPr.append(bordas)

# COLETANDO INFORMAÇÕES

print("================================")
print("     GERADOR DE CERTIFICADOS")
print("================================")

nome = input("Nome do participante: ")
curso = input("Nome do curso: ")
carga_horaria = input("Carga horária: ")
data = input("Data de conclusão: ")



# CRIANDO O DOCUMENTO WORD

documento = Document()

# Configurando a página
secao = documento.sections[0]

secao.orientation = WD_ORIENT.LANDSCAPE
secao.page_width = Inches(11.7)
secao.page_height = Inches(8.3)

secao.top_margin = Inches(0.8)
secao.bottom_margin = Inches(0.8)
secao.left_margin = Inches(0.8)
secao.right_margin = Inches(0.8)

# Adicionando bordas
adicionar_borda(documento)

# TÍTULO DO CERTIFICADO


documento.add_paragraph("\n")

titulo = documento.add_paragraph()
titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

texto_titulo = titulo.add_run("CERTIFICADO")

texto_titulo.bold = True
texto_titulo.font.size = Pt(30)
texto_titulo.font.color.rgb = RGBColor(31, 50, 78)
texto_titulo.font.name = "Arial"

# TEXTO DE APRESENTAÇÃO

subtitulo = documento.add_paragraph()
subtitulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

texto_subtitulo = subtitulo.add_run("DE CONCLUSÃO")

texto_subtitulo.font.size = Pt(14)
texto_subtitulo.font.color.rgb = RGBColor(176, 141, 69)
texto_subtitulo.font.name = "Arial"


# NOME DO PARTICIPANTE


documento.add_paragraph("\n")

paragrafo_nome = documento.add_paragraph()
paragrafo_nome.alignment = WD_ALIGN_PARAGRAPH.CENTER

nome_formatado = paragrafo_nome.add_run(nome)

nome_formatado.bold = True
nome_formatado.font.size = Pt(24)
nome_formatado.font.color.rgb = RGBColor(176, 141, 69)
nome_formatado.font.name = "Arial"



# INFORMAÇÕES DO CURSO


texto = documento.add_paragraph()
texto.alignment = WD_ALIGN_PARAGRAPH.CENTER

texto_formatado = texto.add_run(
    f"Concluiu com êxito o curso de {curso}, "
    f"com carga horária de {carga_horaria} horas."
)

texto_formatado.font.size = Pt(14)
texto_formatado.font.name = "Arial"

# DATA DE CONCLUSÃO


documento.add_paragraph("\n")

data_paragrafo = documento.add_paragraph()
data_paragrafo.alignment = WD_ALIGN_PARAGRAPH.CENTER

data_formatada = data_paragrafo.add_run(
    f"Data de conclusão: {data}"
)

data_formatada.font.size = Pt(12)
data_formatada.font.name = "Arial"



# ASSINATURA


documento.add_paragraph("\n\n")

assinatura = documento.add_paragraph()
assinatura.alignment = WD_ALIGN_PARAGRAPH.CENTER

assinatura.add_run("____________________________")

identificacao = documento.add_paragraph()
identificacao.alignment = WD_ALIGN_PARAGRAPH.CENTER

responsavel = identificacao.add_run(
    "Responsável pela instituição"
)

responsavel.font.size = Pt(11)
responsavel.font.name = "Arial"


# SALVANDO O CERTIFICADO
try:
    documento.save("certificado.docx")
    print("\nCertificado gerado com sucesso!")
    print("Arquivo salvo como certificado.docx")
except PermissionError:
    print("\nErro: Não foi possível salvar o arquivo. Feche o arquivo certificado.docx se estiver aberto e tente novamente.")

