from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def configurar_estilo_base(doc):
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15

    for level, size in [(1, 16), (2, 13), (3, 11.5)]:
        h = doc.styles[f"Heading {level}"]
        h.font.name = "Calibri"
        h.font.size = Pt(size)
        h.font.bold = True
        h.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
        h.paragraph_format.space_before = Pt(12 if level <= 2 else 8)
        h.paragraph_format.space_after = Pt(4)


def sombrear_celula(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def adicionar_tabela(doc, cabecalhos, linhas):
    tabela = doc.add_table(rows=1, cols=len(cabecalhos))
    tabela.style = "Table Grid"
    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr_cells = tabela.rows[0].cells
    for i, texto in enumerate(cabecalhos):
        hdr_cells[i].text = texto
        sombrear_celula(hdr_cells[i], "1B365D")
        for p in hdr_cells[i].paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                r.font.size = Pt(10)

    for idx, linha in enumerate(linhas):
        row_cells = tabela.add_row().cells
        for i, texto in enumerate(linha):
            row_cells[i].text = texto
            if idx % 2 == 1:
                sombrear_celula(row_cells[i], "F2F5F9")
            for p in row_cells[i].paragraphs:
                p.paragraph_format.space_after = Pt(2)
                for r in p.runs:
                    r.font.size = Pt(10)

    doc.add_paragraph()


def gerar_lista2_v02():
    doc = Document()
    configurar_estilo_base(doc)

    section = doc.sections[0]
    hp = section.header.paragraphs[0]
    hp.text = "Universidade de Rio Verde (UniRV) | Processo de Software | Prof. Me. Sergio Souza Novak"
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for r in hp.runs:
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    fp = section.footer.paragraphs[0]
    fp.text = "Lista 2 — Versão 0.2 (Parcial) | Aluno: Rowan Falcão Rodrigues Lopes da Silva"
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in fp.runs:
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    doc.add_heading("LISTA 2 — PERSONALIZAÇÃO DE PROCESSOS E GOVERNANÇA DE TI", level=1)
    doc.add_paragraph(
        "Aluno: Rowan Falcão Rodrigues Lopes da Silva | Curso: 5º Período de Engenharia de Software — UniRV\n"
        "Docente: Me. Sergio Souza Novak | Versão: 0.2 (Parcial) | Data: 02/12/2026"
    )

    doc.add_heading("Controle de Versão", level=2)
    adicionar_tabela(
        doc,
        ["Versão", "Data", "Autor", "Descrição das Alterações"],
        [
            ["0.1", "02/12/2026", "Rowan Falcão Rodrigues Lopes da Silva", "Estrutura inicial do questionário (20 questões)."],
            ["0.2", "02/12/2026", "Rowan Falcão Rodrigues Lopes da Silva", "Preenchimento completo da Parte I (Q1 a Q8) e Parte II (Q9 a Q16)."],
        ],
    )

    # PARTE I
    doc.add_heading("Parte I — Questões Objetivas de Múltipla Escolha (Questões 1 a 8)", level=2)
    objetivas = [
        (
            "Questão 1 — O Processo Padrão Organizacional (OSSP)",
            "Alternativa correta: B",
            "Conforme o CMMI v2.0 (Nível 3 — OPD), a ISO/IEC/IEEE 12207 e Pressman & Maxim (2021), o OSSP é o conjunto institucional, documentado e mantido de definições de processos, políticas, ciclos de vida, artefatos de referência e diretrizes de adaptação (tailoring) que orienta o desenvolvimento e a manutenção de software de forma consistente.",
        ),
        (
            "Questão 2 — Componentes Estruturais do OSSP e Arquitetura ETVX",
            "Alternativa correta: C",
            "Na arquitetura ETVX, cada atividade essencial de engenharia especifica formalmente: Entry (critérios de entrada), Task (tarefas executadas), Verification (verificação da qualidade) e Exit (critérios de saída).",
        ),
        (
            "Questão 3 — Espectro de Formalismo e Falsa Dicotomia",
            "Alternativa correta: D",
            "Personalizar um processo não significa abandonar a qualidade, mas calibrar os mecanismos pelos quais ela é assegurada, preservando um núcleo inegociável (como controle de versão, revisão e critérios de aceitação) mesmo em projetos leves.",
        ),
        (
            "Questão 4 — Process Tailoring e Conjunto de Tarefas (Task Set)",
            "Alternativa correta: A",
            "No modelo genérico de Pressman & Maxim (2021), cada atividade estrutural instancia um Task Set composto por: tarefas de engenharia, produtos de trabalho (artefatos), pontos de garantia da qualidade e marcos do projeto (milestones).",
        ),
        (
            "Questão 5 — Derivação de Projetos e Siglas Técnicas",
            "Alternativa correta: B",
            "Projetos de rigor alto exigem RTFs (Revisões Técnicas Formais) e auditorias IV&V (Verificação e Validação Independentes / Independent Verification and Validation) para mitigar riscos críticos.",
        ),
        (
            "Questão 6 — Respostas de Engenharia à Complexidade Técnica",
            "Alternativa correta: C",
            "O método ATAM (Architecture Tradeoff Analysis Method) reúne arquitetos, desenvolvedores seniores e stakeholders para avaliar sistematicamente compromissos entre atributos de qualidade concorrentes (ex.: desempenho vs. segurança) antes da codificação em larga escala.",
        ),
        (
            "Questão 7 — Governança de TI (EDM) versus Gestão de TI (PBRM)",
            "Alternativa correta: C",
            "Segundo o COBIT 2019 e a ISO/IEC 38500:2015, a Governança atua no domínio EDM (Evaluate, Direct, Monitor), definindo direcionamento, prioridades e limites de risco; a Gestão atua no domínio PBRM (Plan, Build, Run, Monitor), planejando, construindo e operando as soluções.",
        ),
        (
            "Questão 8 — Governança, Riscos, Compliance (GRC) e LGPD",
            "Alternativa correta: C",
            "A LGPD (Lei nº 13.709/2018) impacta diretamente todo o ciclo técnico do software: requisitos (consentimento e exclusão), arquitetura (criptografia e minimização), testes (validação de RBAC e vazamentos) e operação (logs imutáveis de acesso).",
        ),
    ]
    for titulo, alt, just in objetivas:
        doc.add_heading(titulo, level=3)
        p = doc.add_paragraph()
        p.add_run(alt).bold = True
        doc.add_paragraph(f"Justificativa: {just}")

    # PARTE II
    doc.add_heading("Parte II — Questões Discursivas (Questões 9 a 16)", level=2)
    discursivas = [
        (
            "Questão 9 — A Falsa Dicotomia entre Agilidade e Disciplina",
            "Existe uma falsa dicotomia porque agilidade não equivale à ausência de processo ou de controles de engenharia, mas à eliminação de burocracia que não agrega valor. Equipes que confundem processos leves com improviso acumulam dívida técnica e caos operacional (PRESSMAN; MAXIM, 2021). Mesmo em projetos pequenos e de rigor leve, quatro práticas do núcleo inegociável devem ser preservadas: (1) controle de versões (Git), garantindo rastreabilidade e reversão segura; (2) revisão por pares, para detecção precoce de defeitos e compartilhamento de conhecimento; (3) critérios claros de aceitação e testes essenciais, assegurando conformidade funcional; e (4) backup e deploy controlado, prevenindo perda de dados e indisponibilidade.",
        ),
        (
            "Questão 10 — Funcionamento em Dois Níveis e Componentes do OSSP",
            "A arquitetura em dois níveis do OSSP (CMMI INSTITUTE, 2018) opera em malha fechada sob coordenação do Grupo de Engenharia de Processos (EPG/SEPG): no Nível Organizacional, mantém-se o padrão institucional, políticas, ciclos de vida e diretrizes de tailoring; no Nível de Projeto, cada iniciativa deriva um processo personalizado adequado ao seu contexto e retorna lições aprendidas e métricas ao nível organizacional (retroalimentação). A Biblioteca de Ativos de Processo (PAL) armazena templates, checklists e modelos oficiais reutilizáveis, enquanto o Repositório de Medição Organizacional consolida séries históricas de indicadores (como defeitos, retrabalho e SLA) para apoiar estimativas e melhoria contínua.",
        ),
        (
            "Questão 11 — Processo Padrão versus Processo Personalizado",
            "O Processo Padrão (OSSP) é a referência institucional única e genérica da organização, ao passo que o Processo Personalizado é a instância adaptada desse padrão para um projeto específico mediante regras de tailoring. A organização mantém padronização sem burocratizar projetos simples nem fragilizar projetos críticos ao calibrar o rigor conforme risco, complexidade e criticidade: mantendo um núcleo inegociável comum, uma Landing Page recebe fluxo leve e rápido, um App de Simulação adota rigor moderado e um Motor Antifraude PIX exige controles formais, auditorias e testes extensivos.",
        ),
        (
            "Questão 12 — Práticas de Engenharia para Alta Complexidade Técnica",
            "(a) Provas de Conceito (PoCs): experimentos técnicos rápidos para validar viabilidade de tecnologias, integrações ou desempenho antes do comprometimento do projeto; reduzem risco de inviabilidade tardia. (b) Prototipação Técnica: construção de versões preliminares focadas em arquitetura, hardware IoT ou fluxos críticos para validar comportamento e interfaces; evita retrabalho estrutural. (c) Revisões Arquiteturais (ATAM): avaliação sistemática com arquitetos e stakeholders para equilibrar atributos de qualidade concorrentes (ex.: latência vs. segurança); previne falhas arquiteturais onerosas. (d) Testes de Carga Automatizados: simulação contínua de picos de concorrência e contenção transacional; garante estabilidade e capacidade antes da produção.",
        ),
        (
            "Questão 13 — Proporcionalidade do Rigor ao Risco e Criticidade",
            "A regra estabelece que o nível de formalismo, verificação e auditoria deve ser guiado pelo impacto de uma falha (risco e criticidade), e não apenas pelo número de pessoas na equipe. Uma equipe de 3 desenvolvedores construindo o software de uma bomba de infusão hospitalar atua em risco extremo (impacto direto à vida humana), exigindo rigor alto: rastreabilidade completa, Revisões Técnicas Formais (RTFs), verificação independente (IV&V) e testes exaustivos. Em contraste, uma equipe de 8 desenvolvedores criando um site promocional temporário atua em risco baixo, demandando rigor leve focado em entregas rápidas, controle de versão e revisão básica.",
        ),
        (
            "Questão 14 — Decisões Administrativas e a Síndrome do Atalho",
            "(i) Prazos irreais (síndrome do atalho): pressionam a equipe a suprimir revisões, testes e refatorações, elevando a taxa de defeitos em produção. (ii) Ausência de ambientes de homologação (staging): força validações diretamente em produção, expondo usuários finais a falhas graves e indisponibilidade. (iii) Alta rotatividade (turnover): provoca perda de conhecimento arquitetural e de domínio, aumentando o tempo de correção e a introdução de regressões. (iv) Acúmulo não gerenciado de dívida técnica: degrada progressivamente a manutenibilidade do código, tornando futuras alterações lentas, caras e propensas a erros.",
        ),
        (
            "Questão 15 — Estruturas de Governança e Conformidade à LGPD",
            "Na Governança de TI: o Comitê de TI alinha investimentos às prioridades estratégicas; o CIO/CTO define direcionamento tecnológico; o PMO acompanha portfólio, prazos e orçamento; o SQA assegura aderência aos processos e qualidade; o CISO responde pela segurança da informação; os POs priorizam valor de negócio; e a Auditoria Interna avalia conformidade e controles. A Auditoria Interna precisa reportar-se de forma independente (ao conselho/comitê, nunca à operação de TI) para evitar conflito de interesses e preservar o poder de veto pré-release. A LGPD (Lei nº 13.709/2018) impacta: Requisitos (consentimento, finalidade e exclusão), Arquitetura (criptografia, anonimização e minimização de dados), Testes (validação de RBAC e prevenção de vazamentos) e Operação (logs imutáveis de acesso e resposta a incidentes).",
        ),
        (
            "Questão 16 — Diagnóstico Organizacional e Cadeia de Valor da Governança",
            "Plano de intervenção em quatro eixos: (1) Priorização Estratégica e Portfólio (PMO/Comitê de TI), exigindo análise de ROI antes de iniciar demandas; (2) Política de Segurança e Conformidade (CISO), eliminando acessos irrestritos e protegendo dados; (3) Esteira de Entrega Controlada, substituindo deploy direto em produção por ambientes de homologação (staging), revisão por pares e testes automatizados; e (4) Gestão de Qualidade e Dívida Técnica, atacando as causas da taxa de retrabalho (>38%) com critérios de aceite e métricas. A cadeia institucional de valor conecta Objetivos Estratégicos → Direcionamento da Governança (EDM) → Gestão e Execução de Processos (PBRM/OSSP) → Qualidade e Confiabilidade do Software → Valor para o Negócio.",
        ),
    ]
    for titulo, resp in discursivas:
        doc.add_heading(titulo, level=3)
        doc.add_paragraph(resp)

    # PARTE III (mantida como marcadores para o próximo prompt)
    doc.add_heading("Parte III — Questões de Cálculos Matemáticos Aplicados (Questões 17 a 20)", level=2)
    for i in range(17, 21):
        doc.add_heading(f"Questão {i}", level=3)
        doc.add_paragraph("Fórmula: [A preencher]")
        doc.add_paragraph("Desenvolvimento Numérico: [A preencher]")
        doc.add_paragraph("Interpretação Técnica: [A preencher]")

    doc.save("Lista2_Processos_Governanca_RowanFalcao.docx")


if __name__ == "__main__":
    gerar_lista2_v02()
    print("Lista 2 v0.2 (Partes I e II) gerada com sucesso.")
