from docx import Document

def criar_esqueleto(nome_arquivo, titulo, subtitulo):
    doc = Document()
    doc.add_heading(titulo, level=1)
    doc.add_paragraph(subtitulo)
    doc.add_paragraph("Autor: Rowan Falcão Rodrigues Lopes da Silva | Versão: 0.1 | Data: 02/12/2026")
    doc.add_paragraph("Histórico de Versões: v0.1 (02/12/2026) - Estrutura inicial das seções.")
    secoes = [
        "1. Modelos de Ciclo de Vida Aprovados",
        "2. Arquitetura de Atividades (ETVX)",
        "3. Núcleo Inegociável e Diretrizes de Tailoring",
        "4. Biblioteca de Ativos de Processo (PAL)",
        "5. Repositório de Medição Organizacional",
        "6. Cálculo e Justificativa do Rigor (IRP)" if "SEI" in nome_arquivo else "6. Análise Comparativa Final (SEI UniRV vs. Academia de Terceira Idade)"
    ]
    for s in secoes:
        doc.add_heading(s, level=2)
        doc.add_paragraph("[A preencher na v0.2]")
    doc.save(nome_arquivo)

criar_esqueleto(
    "OSSP_SEI_UniRV_RowanFalcao.docx",
    "PROCESSO - PADRÃO ORGANIZACIONAL (OSSP) - SEI (UNIRV)",
    "Sistema Acadêmico Integrado (SEI) - Universidade de Rio Verde"
)
criar_esqueleto(
    "OSSP_Academia_TerceiraIdade_RowanFalcao.docx",
    "PROCESSO - PADRÃO ORGANIZACIONAL (OSSP) - ACADEMIA DE TERCEIRA IDADE",
    "Sistema de Cadastro de Idosos - Academia Privada"
)