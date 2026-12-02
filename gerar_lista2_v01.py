from docx import Document


def criar_esqueleto_lista2():
    doc = Document()
    doc.add_heading("LISTA 2 — PERSONALIZAÇÃO DE PROCESSOS E GOVERNANÇA DE TI", level=1)
    doc.add_paragraph("Disciplina: Processo de Software (5º Período — Engenharia de Software — UniRV)")
    doc.add_paragraph("Docente: Me. Sergio Souza Novak | Autor: Rowan Falcão Rodrigues Lopes da Silva")
    doc.add_paragraph("Versão: 0.1 | Data: 02/12/2026")
    doc.add_paragraph("Histórico de Versões: v0.1 (02/12/2026) - Estrutura inicial do questionário (20 questões).")

    doc.add_heading("Parte I — Questões Objetivas (1 a 8)", level=2)
    for i in range(1, 9):
        doc.add_paragraph(f"Questão {i}: [A preencher]")

    doc.add_heading("Parte II — Questões Discursivas (9 a 16)", level=2)
    for i in range(9, 17):
        doc.add_paragraph(f"Questão {i}: [A preencher]")

    doc.add_heading("Parte III — Cálculos Aplicados (17 a 20)", level=2)
    for i in range(17, 21):
        doc.add_heading(f"Questão {i}", level=3)
        doc.add_paragraph("Fórmula: [A preencher]")
        doc.add_paragraph("Desenvolvimento Numérico: [A preencher]")
        doc.add_paragraph("Interpretação Técnica: [A preencher]")

    doc.save("Lista2_Processos_Governanca_RowanFalcao.docx")


if __name__ == "__main__":
    criar_esqueleto_lista2()
    print("Esqueleto v0.1 da Lista 2 gerado com sucesso.")
