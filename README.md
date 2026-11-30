# Gerador de Certificados com Python

Este projeto foi desenvolvido como parte dos meus estudos em Python, com o objetivo de praticar programação e explorar como a automação pode facilitar tarefas do dia a dia.

A proposta foi criar um programa que recebe informações como nome do participante, curso, carga horária e data de conclusão, utilizando esses dados para gerar automaticamente um certificado em Word.

## Como funciona?

Ao executar o programa, o usuário informa os dados solicitados e o Python cria um documento Word personalizado.

O certificado possui:
- Título e textos formatados.
- Nome do participante em destaque.
- Bordas decorativas.
- Cores e alinhamento personalizados.
- Data de conclusão.
- Espaço para assinatura.

## Tecnologias utilizadas

- Python
- Biblioteca python-docx
- Microsoft Word

## Como executar

Instale a biblioteca necessária:

```bash
pip install python-docx
```

Execute o programa pelo terminal:

```bash
python main.py
```

Em seguida, informe os dados solicitados. O certificado será gerado automaticamente no formato `.docx`.

## Aprendizados

Durante o desenvolvimento, pratiquei conceitos importantes de Python, como:

- Variáveis e entrada de dados.
- Funções e métodos.
- Orientação a objetos.
- Manipulação de documentos Word.
- Formatação de textos e parágrafos.
- Tratamento de exceções.
- Utilização de bibliotecas externas.

Além de colocar em prática os conceitos estudados, o projeto me permitiu conhecer um pouco mais sobre automação de documentos utilizando Python.

## Próximas melhorias

Pretendo continuar desenvolvendo o projeto, adicionando funcionalidades como geração de múltiplos certificados e exportação para PDF.

---

Projeto desenvolvido durante meus estudos de Python e construção de portfólio.



## Resultado do projeto

Abaixo está um exemplo do certificado gerado pelo programa:

![Certificado gerado](./imagens/certificado.png)