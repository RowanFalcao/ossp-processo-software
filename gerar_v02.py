from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def configurar_pagina_e_estilos_abnt(doc):
    # Papel A4 (21,0 cm x 29,7 cm) e margens ABNT (sup/esq 3 cm, inf/dir 2 cm)
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(3.0)
    section.left_margin = Cm(3.0)
    section.bottom_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for level, size in [(1, 14), (2, 12), (3, 12)]:
        h = doc.styles[f"Heading {level}"]
        h.font.name = "Arial"
        h.font.size = Pt(size)
        h.font.bold = True
        h.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
        h.paragraph_format.line_spacing = 1.5
        h.paragraph_format.space_before = Pt(12 if level <= 2 else 8)
        h.paragraph_format.space_after = Pt(6)
        h.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT


def adicionar_paragrafo_abnt(doc, texto, bold=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(texto)
    r.font.name = "Arial"
    r.font.size = Pt(12)
    r.bold = bold
    return p


def adicionar_item_lista(doc, texto):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(texto)
    r.font.name = "Arial"
    r.font.size = Pt(12)
    return p


def adicionar_legenda_acima(doc, tipo, numero, titulo):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(f"{tipo} {numero} — {titulo}")
    r.font.name = "Arial"
    r.font.size = Pt(10)
    r.bold = True


def adicionar_fonte_abaixo(doc, origem="Elaborado pelo autor (2026)."):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(10)
    r = p.add_run(f"Fonte: {origem}")
    r.font.name = "Arial"
    r.font.size = Pt(10)


def configurar_repeticao_cabecalho_e_quebra(row, is_header=False):
    trPr = row._tr.get_or_add_trPr()
    cantSplit = OxmlElement("w:cantSplit")
    trPr.append(cantSplit)
    if is_header:
        tblHeader = OxmlElement("w:tblHeader")
        trPr.append(tblHeader)


def aplicar_bordas_ibge(tabela):
    # Estilo IBGE para Tabelas: sem bordas verticais internas/externas;
    # borda horizontal superior e inferior no cabeçalho e borda inferior no rodapé.
    tblPr = tabela._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side, val, sz in [
        ("top", "single", "8"),
        ("bottom", "single", "8"),
        ("left", "none", "0"),
        ("right", "none", "0"),
        ("insideH", "none", "0"),
        ("insideV", "none", "0"),
    ]:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        if sz != "0":
            el.set(qn("w:sz"), sz)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)

    # Linha inferior na linha de cabeçalho
    for cell in tabela.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = OxmlElement("w:tcBorders")
        bottom = OxmlElement("w:bottom")
        bottom.set(qn("w:val"), "single")
        bottom.set(qn("w:sz"), "6")
        bottom.set(qn("w:space"), "0")
        bottom.set(qn("w:color"), "000000")
        tcBorders.append(bottom)
        tcPr.append(tcBorders)


def sombrear_celula(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def adicionar_quadro(doc, numero, titulo, cabecalhos, linhas, fonte="Elaborado pelo autor (2026)."):
    adicionar_legenda_acima(doc, "Quadro", numero, titulo)
    tabela = doc.add_table(rows=1, cols=len(cabecalhos))
    tabela.style = "Table Grid"
    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER

    configurar_repeticao_cabecalho_e_quebra(tabela.rows[0], is_header=True)
    hdr_cells = tabela.rows[0].cells
    for i, texto in enumerate(cabecalhos):
        hdr_cells[i].text = ""
        sombrear_celula(hdr_cells[i], "E6ECF5")
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(texto)
        r.font.name = "Arial"
        r.font.size = Pt(10)
        r.bold = True

    for linha in linhas:
        row = tabela.add_row()
        configurar_repeticao_cabecalho_e_quebra(row, is_header=False)
        for i, texto in enumerate(linha):
            row.cells[i].text = ""
            p = row.cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(texto)
            r.font.name = "Arial"
            r.font.size = Pt(10)

    adicionar_fonte_abaixo(doc, fonte)


def adicionar_tabela_ibge(doc, numero, titulo, cabecalhos, linhas, fonte="Elaborado pelo autor (2026)."):
    adicionar_legenda_acima(doc, "Tabela", numero, titulo)
    tabela = doc.add_table(rows=1, cols=len(cabecalhos))
    tabela.alignment = WD_TABLE_ALIGNMENT.CENTER

    configurar_repeticao_cabecalho_e_quebra(tabela.rows[0], is_header=True)
    hdr_cells = tabela.rows[0].cells
    for i, texto in enumerate(cabecalhos):
        hdr_cells[i].text = ""
        p = hdr_cells[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i > 0 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_after = Pt(2)
        r = p.add_run(texto)
        r.font.name = "Arial"
        r.font.size = Pt(10)
        r.bold = True

    for linha in linhas:
        row = tabela.add_row()
        configurar_repeticao_cabecalho_e_quebra(row, is_header=False)
        for i, texto in enumerate(linha):
            row.cells[i].text = ""
            p = row.cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if i in (1, 2, 3) and len(linha) >= 3 else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(texto)
            r.font.name = "Arial"
            r.font.size = Pt(10)

    aplicar_bordas_ibge(tabela)
    adicionar_fonte_abaixo(doc, fonte)


def adicionar_cabecalho_institucional(doc, titulo, subtitulo):
    section = doc.sections[0]
    hp = section.header.paragraphs[0]
    hp.text = "Universidade de Rio Verde (UniRV) | Processo de Software | Prof. Me. Sergio Souza Novak"
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for r in hp.runs:
        r.font.name = "Arial"
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

    fp = section.footer.paragraphs[0]
    fp.text = "OSSP — Versão 1.0 | Autor: Rowan Falcão Rodrigues Lopes da Silva"
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in fp.runs:
        r.font.name = "Arial"
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

    doc.add_heading(titulo, level=1)
    adicionar_paragrafo_abnt(doc, subtitulo, bold=True, align=WD_ALIGN_PARAGRAPH.LEFT)
    adicionar_paragrafo_abnt(
        doc,
        "Autor: Rowan Falcão Rodrigues Lopes da Silva | Versão: 1.0 | Data: 02/12/2026\n"
        "Disciplina: Processo de Software (5º Período — Engenharia de Software — UniRV) | "
        "Docente: Me. Sergio Souza Novak",
        align=WD_ALIGN_PARAGRAPH.LEFT,
    )

    doc.add_heading("CONTROLE DE VERSÃO", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "O histórico de revisões e consolidação deste documento é apresentado no Quadro 1.",
    )
    adicionar_quadro(
        doc,
        1,
        "Histórico de versões do documento OSSP",
        ["Versão", "Data", "Autor", "Descrição das Alterações"],
        [
            ["0.1", "02/12/2026", "Rowan Falcão Rodrigues Lopes da Silva", "Estrutura inicial das seções obrigatórias do OSSP."],
            ["0.2", "02/12/2026", "Rowan Falcão Rodrigues Lopes da Silva", "Preenchimento completo das 6 seções, diagrama ETVX, controles LGPD e cálculo do IRP."],
            ["1.0", "02/12/2026", "Rowan Falcão Rodrigues Lopes da Silva", "Adequação integral às normas ABNT (NBR 14724, 6024, 10520, 6023 e IBGE) e consolidação final."],
        ],
    )


def adicionar_diagrama_etvx(doc, numero_fig=1):
    adicionar_legenda_acima(doc, "Figura", numero_fig, "Fluxo padrão ETVX (Entry, Task, Verification, Exit) adotado no OSSP")
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(4)
    run = p_img.add_run()
    run.add_picture("docs/etvx-fluxo.png", width=Cm(14.0))
    adicionar_fonte_abaixo(doc, "Elaborado pelo autor (2026).")


def adicionar_referencias_abnt(doc):
    doc.add_heading("REFERÊNCIAS", level=2)
    refs = [
        "BRASIL. Lei nº 13.709, de 14 de agosto de 2018. Lei Geral de Proteção de Dados Pessoais (LGPD). Brasília, DF: Presidência da República, 2018.",
        "CMMI INSTITUTE. CMMI Model V2.0: Capability Maturity Model Integration for Development. Pittsburgh: CMMI Institute, 2018.",
        "INTERNATIONAL ORGANIZATION FOR STANDARDIZATION. ISO/IEC/IEEE 12207:2017: Systems and software engineering — Software life cycle processes. Geneva: ISO, 2017.",
        "PRESSMAN, Roger S.; MAXIM, Bruce R. Engenharia de Software: Uma Abordagem Profissional. 9. ed. Porto Alegre: AMGH, 2021.",
    ]
    for r in refs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(12)
        run = p.add_run(r)
        run.font.name = "Arial"
        run.font.size = Pt(12)


def gerar_ossp_sei():
    doc = Document()
    configurar_pagina_e_estilos_abnt(doc)
    adicionar_cabecalho_institucional(
        doc,
        "PROCESSO PADRÃO ORGANIZACIONAL (OSSP) — SEI (UNIRV)",
        "Sistema Acadêmico Integrado (SEI) — Universidade de Rio Verde",
    )

    # 1 Modelos de Ciclo de Vida Aprovados
    doc.add_heading("1 MODELOS DE CICLO DE VIDA APROVADOS", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "Em conformidade com o CMMI v2.0 Nível 3 — Organizational Process Definition (CMMI INSTITUTE, 2018) "
        "e com a norma ISO/IEC/IEEE 12207 (INTERNATIONAL ORGANIZATION FOR STANDARDIZATION, 2017), o Sistema "
        "Acadêmico Integrado (SEI) da UniRV opera em ambiente de alta criticidade, atendendo milhares de "
        "alunos, docentes e setores administrativos. Para equilibrar previsibilidade institucional e "
        "agilidade operacional, o OSSP aprova dois modelos de ciclo de vida complementares, alinhados às "
        "práticas de engenharia descritas por Pressman e Maxim (2021):"
    )
    adicionar_item_lista(
        doc,
        "Modelo Ágil-Híbrido em Sprints (Scrum adaptado com portões de homologação): adotado para evolução "
        "planejada de funcionalidades acadêmicas e administrativas, como novos fluxos de matrícula online, "
        "lançamento de notas e frequências, emissão de históricos e diplomas digitais, módulo financeiro/boletos "
        "e adequações de integração com bases governamentais (MEC/e-MEC). As Sprints possuem duração fixa de "
        "2 semanas, com planejamento formal, revisão por pares e janela controlada de implantação."
    )
    adicionar_item_lista(
        doc,
        "Modelo Kanban de Sustentação e Resposta Rápida: adotado exclusivamente para correções emergenciais "
        "em períodos críticos do calendário acadêmico (picos severos de acesso simultâneo durante matrículas "
        "e fechamento de semestre), incidentes de geração de boletos ou indisponibilidade de integração com o "
        "e-MEC. O fluxo contínuo prioriza redução do tempo médio de recuperação (MTTR) sem suprimir os "
        "controles de segurança e rastreabilidade."
    )

    # 2 Arquitetura de Atividades (ETVX)
    doc.add_heading("2 ARQUITETURA DE ATIVIDADES (ETVX)", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "Toda alteração ou nova funcionalidade destinada ao ambiente de produção do SEI deve seguir "
        "rigorosamente o fluxo ETVX (Entry, Task, Verification, Exit), conforme ilustrado na Figura 1 e "
        "detalhado no Quadro 2."
    )
    adicionar_diagrama_etvx(doc, 1)
    adicionar_quadro(
        doc,
        2,
        "Critérios e atividades obrigatórias ETVX para o SEI (UniRV)",
        ["Fase ETVX", "Critérios e Atividades Obrigatórias no SEI"],
        [
            [
                "Entry (Entrada)",
                "Requisição acadêmica ou chamado formalizado e priorizado; especificação de regras acadêmicas "
                "(pré-requisitos de matrícula, cálculo de médias, layout de diploma digital ou regra de "
                "boleto); análise de impacto na LGPD e nas integrações MEC/e-MEC.",
            ],
            [
                "Task (Tarefas)",
                "Desenvolvimento em branch dedicada no Git; implementação de controles de acesso RBAC; "
                "tratamento seguro de dados pessoais; criação e atualização de testes automatizados unitários, "
                "de integração (módulo financeiro e bases governamentais) e scripts de carga.",
            ],
            [
                "Verification (Verificação)",
                "Revisão por pares obrigatória (Pull Request aprovado por pelo menos 2 desenvolvedores); "
                "execução de testes de carga simulando picos simultâneos de matrícula; validação funcional "
                "das regras acadêmicas pela área solicitante em ambiente de homologação; verificação de "
                "conformidade LGPD e segurança.",
            ],
            [
                "Exit (Saída)",
                "Backup pré-deploy validado; plano de rollback documentado; Termo de Homologação assinado "
                "pelo responsável acadêmico/TI; implantação em janela controlada com monitoramento ativo "
                "de logs e métricas de desempenho.",
            ],
        ],
    )

    # 3 Núcleo Inegociável e Diretrizes de Tailoring
    doc.add_heading("3 NÚCLEO INEGOCIÁVEL E DIRETRIZES DE TAILORING", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "Conforme Pressman e Maxim (2021), a personalização de processos preserva um núcleo inegociável de "
        "controles que não pode ser suprimido em nenhuma demanda do SEI, garantindo conformidade com a Lei "
        "Geral de Proteção de Dados Pessoais — LGPD (BRASIL, 2018):"
    )
    for item in [
        "Controle de versões em Git com histórico rastreável e revisão por pares antes do merge.",
        "Segregação de acessos baseada em papéis (RBAC) para alunos, docentes, financeiro e secretaria.",
        "Proteção de dados pessoais e acadêmicos em conformidade com a LGPD (criptografia, logs de acesso e minimização).",
        "Backup pré-deploy verificado e plano de rollback pronto antes de qualquer alteração em produção.",
        "Testes de integração com o módulo financeiro/boletos e auditoria de integridade de notas e frequências.",
        "Validação de conformidade para emissão de históricos, diplomas digitais e envio de dados ao MEC/e-MEC.",
    ]:
        adicionar_item_lista(doc, item)

    adicionar_paragrafo_abnt(
        doc,
        "Diretrizes de Tailoring (Flexibilização Controlada): demandas de baixo risco e sem alteração de "
        "regras de negócio críticas — como relatórios informativos somente leitura, ajustes visuais de "
        "interface ou correções textuais — podem simplificar a etapa de testes de carga extensivos e "
        "substituir a matriz completa de rastreabilidade por checklist reduzido de verificação, mantendo "
        "obrigatórios o controle de versão, a revisão por pares e o backup pré-deploy."
    )

    # 4 Biblioteca de Ativos de Processo (PAL)
    doc.add_heading("4 BIBLIOTECA DE ATIVOS DE PROCESSO (PAL)", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "O departamento de TI da UniRV mantém os ativos padronizados listados no Quadro 3 na Biblioteca de "
        "Ativos de Processo (PAL) para uso obrigatório nos projetos do SEI (CMMI INSTITUTE, 2018)."
    )
    adicionar_quadro(
        doc,
        3,
        "Ativos padronizados da Biblioteca de Ativos de Processo (PAL) do SEI",
        ["Ativo / Artefato", "Finalidade Institucional"],
        [
            ["Template de Requisição Acadêmica", "Padronizar o levantamento de regras de matrícula, notas, diplomas e demandas do e-MEC."],
            ["Matriz de Rastreabilidade", "Vincular requisitos acadêmicos e legais aos casos de teste e módulos impactados."],
            ["Checklist de Segurança e LGPD", "Verificar proteção de dados pessoais, RBAC, trilhas de auditoria e retenção."],
            ["Plano de Rollback", "Definir procedimento técnico imediato de reversão em caso de falha pós-implantação."],
            ["Termo de Homologação", "Formalizar o aceite da área acadêmica/administrativa antes da subida em produção."],
        ],
    )

    # 5 Repositório de Medição Organizacional
    doc.add_heading("5 REPOSITÓRIO DE MEDIÇÃO ORGANIZACIONAL", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "O Repositório de Medição Organizacional coleta séries históricas para apoiar decisões de "
        "capacidade, qualidade e governança do SEI, conforme os indicadores apresentados no Quadro 4."
    )
    adicionar_quadro(
        doc,
        4,
        "Indicadores históricos obrigatórios (KPIs) do SEI",
        ["Indicador (KPI)", "Objetivo e Meta de Referência"],
        [
            ["Disponibilidade (SLA) em Matrículas", "Garantir disponibilidade >= 99,9% durante janelas de matrícula e fechamento de semestre."],
            ["MTTR (Tempo Médio de Recuperação)", "Reduzir o tempo de restauração de incidentes críticos em produção para <= 30 minutos."],
            ["Defeitos Pós-Implantação", "Monitorar falhas escapadas para produção por release, visando tendência decrescente."],
            ["Taxa de Retrabalho", "Medir percentual de esforço gasto em correções de requisitos ou falhas de homologação."],
            ["Satisfação de Alunos e Docentes", "Avaliar periodicamente a usabilidade e estabilidade percebida nos portais acadêmicos."],
        ],
    )

    # 6 Cálculo e Justificativa do Rigor (IRP)
    doc.add_heading("6 CÁLCULO E JUSTIFICATIVA DO RIGOR (IRP)", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "O Índice de Rigor de Processo (IRP) orienta a calibração do OSSP segundo quatro dimensões "
        "avaliadas na escala {1, 2, 3}: Tamanho/Escala (T), Criticidade (C), Risco/Regulatório (R) e "
        "Complexidade Técnica (K), utilizando a fórmula ponderada IRP = 0,25×T + 0,30×C + 0,25×R + 0,20×K. "
        "Os valores atribuídos e a composição numérica do cálculo constam na Tabela 1."
    )
    adicionar_tabela_ibge(
        doc,
        1,
        "Composição numérica do Índice de Rigor de Processo (IRP) do SEI",
        ["Dimensão", "Nota (1 a 3)", "Peso", "Contribuição"],
        [
            ["T — Tamanho / Escala (milhares de usuários simultâneos)", "3", "0,25", "0,75"],
            ["C — Criticidade (matrículas, notas, diplomas e boletos)", "3", "0,30", "0,90"],
            ["R — Risco / Regulatório (LGPD e conformidade MEC/e-MEC)", "3", "0,25", "0,75"],
            ["K — Complexidade Técnica (integrações e picos de carga)", "3", "0,20", "0,60"],
            ["Total (IRP)", "—", "1,00", "3,00"],
        ],
    )
    adicionar_paragrafo_abnt(
        doc,
        "Cálculo: IRP = 0,25(3) + 0,30(3) + 0,25(3) + 0,20(3) = 0,75 + 0,90 + 0,75 + 0,60 = 3,00. "
        "O resultado IRP = 3,00 (Nível de Rigor Alto) justifica integralmente a adoção de ciclo ágil-híbrido "
        "com portões formais, revisão por pares dupla, testes de carga, plano de rollback e controles rígidos "
        "de segurança e conformidade legal (BRASIL, 2018)."
    )

    adicionar_referencias_abnt(doc)
    doc.save("OSSP_SEI_UniRV_RowanFalcao.docx")


def gerar_ossp_academia():
    doc = Document()
    configurar_pagina_e_estilos_abnt(doc)
    adicionar_cabecalho_institucional(
        doc,
        "PROCESSO PADRÃO ORGANIZACIONAL (OSSP) — ACADEMIA DE TERCEIRA IDADE",
        "Sistema de Cadastro de Idosos — Academia Privada",
    )

    # 1 Modelos de Ciclo de Vida Aprovados
    doc.add_heading("1 MODELOS DE CICLO DE VIDA APROVADOS", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "O Sistema de Cadastro de Idosos é desenvolvido por uma software house enxuta (equipe de 3 a 5 "
        "desenvolvedores e orçamento restrito). Seguindo as diretrizes de adaptação de processos da norma "
        "ISO/IEC/IEEE 12207 (INTERNATIONAL ORGANIZATION FOR STANDARDIZATION, 2017) e de Pressman e Maxim "
        "(2021), o OSSP aprova o modelo Iterativo-Incremental (Scrum Enxuto) com Sprints de 1 a 2 semanas "
        "para evitar burocracia paralisante e garantir entregas contínuas de valor."
    )
    adicionar_paragrafo_abnt(
        doc,
        "Cada Sprint prioriza incrementos funcionais — como cadastro de alunos idosos, fichas de "
        "anamnese, registro de restrições físicas, controle de planos/mensalidades e frequência em "
        "aulas adaptadas — validados diretamente ao final do ciclo pelos gestores e educadores físicos "
        "da academia."
    )

    # 2 Arquitetura de Atividades (ETVX)
    doc.add_heading("2 ARQUITETURA DE ATIVIDADES (ETVX)", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "O fluxo ETVX (Entry, Task, Verification, Exit) é aplicado de forma simplificada e disciplinada, "
        "garantindo qualidade funcional, acessibilidade para o público idoso e proteção dos dados de saúde, "
        "conforme ilustrado na Figura 1 e especificado no Quadro 2."
    )
    adicionar_diagrama_etvx(doc, 1)
    adicionar_quadro(
        doc,
        2,
        "Fluxo ETVX simplificado para o Sistema da Academia de Terceira Idade",
        ["Fase ETVX", "Critérios e Atividades Obrigatórias na Academia"],
        [
            [
                "Entry (Entrada)",
                "História de Usuário priorizada com critérios de aceite claros (cadastro de contato "
                "de emergência, anexo de atestado médico ou lançamento de mensalidade).",
            ],
            [
                "Task (Tarefas)",
                "Implementação em branch no Git; aplicação de interface com alta acessibilidade (fontes "
                "ampliadas, contraste adequado e navegação simples); proteção e controle de acesso às "
                "fichas de anamnese e atestados médicos.",
            ],
            [
                "Verification (Verificação)",
                "Revisão por pares no Pull Request; testes de usabilidade e acessibilidade simulando o uso "
                "pela recepção e alunos idosos; verificação de privacidade e restrição de acesso aos dados "
                "sensíveis de saúde (Art. 11 da LGPD).",
            ],
            [
                "Exit (Saída)",
                "Checklist simples de deploy concluído; backup automático verificado; validação rápida "
                "com o gestor ou educador físico da academia.",
            ],
        ],
    )

    # 3 Núcleo Inegociável e Diretrizes de Tailoring
    doc.add_heading("3 NÚCLEO INEGOCIÁVEL E DIRETRIZES DE TAILORING", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "Mesmo em um projeto de pequeno porte, os seguintes controles formam o Núcleo Inegociável, "
        "assegurando o cumprimento do Art. 11 da LGPD (BRASIL, 2018) sobre dados sensíveis de saúde:"
    )
    for item in [
        "Controle de versões em Git e revisão por pares antes da integração na branch principal.",
        "Criptografia e controle de acesso restrito às fichas de anamnese, restrições físicas e atestados médicos (dados sensíveis de saúde sob o Art. 11 da LGPD).",
        "Registro obrigatório de termo de consentimento do idoso ou responsável legal.",
        "Backup automático periódico da base de dados e dos arquivos de atestados.",
    ]:
        adicionar_item_lista(doc, item)

    adicionar_paragrafo_abnt(
        doc,
        "Diretrizes de Tailoring (Simplificação Proporcional): artefatos pesados típicos de grandes "
        "corporações — como matriz de rastreabilidade formal, comitê de mudança (CAB), planos extensos "
        "de teste de carga e termos formais de homologação multipáginas — são dispensados e substituídos "
        "por critérios de aceite na própria História de Usuário e checklists enxutos (PRESSMAN; MAXIM, 2021)."
    )

    # 4 Biblioteca de Ativos de Processo (PAL)
    doc.add_heading("4 BIBLIOTECA DE ATIVOS DE PROCESSO (PAL)", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "A Biblioteca de Ativos de Processo (CMMI INSTITUTE, 2018) é mantida de forma enxuta para não "
        "sobrecarregar a equipe de 3 a 5 desenvolvedores, conforme os artefatos descritos no Quadro 3."
    )
    adicionar_quadro(
        doc,
        3,
        "Ativos enxutos da PAL para o Sistema da Academia",
        ["Ativo / Artefato", "Finalidade"],
        [
            ["Modelo de História de Usuário", "Descrever funcionalidades com critérios de aceite objetivos e requisitos de acessibilidade."],
            ["Checklist Enxuto de LGPD/Saúde", "Garantir conformidade com o Art. 11 da LGPD para anamnese e atestados médicos."],
            ["Termo de Consentimento do Idoso", "Formalizar a autorização de tratamento de dados pessoais e sensíveis de saúde."],
            ["Checklist Simples de Deploy", "Conferir backup automático, variáveis de ambiente e estabilidade pós-publicação."],
        ],
    )

    # 5 Repositório de Medição Organizacional
    doc.add_heading("5 REPOSITÓRIO DE MEDIÇÃO ORGANIZACIONAL", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "São coletadas quatro métricas práticas e de baixo custo operacional, detalhadas no Quadro 4."
    )
    adicionar_quadro(
        doc,
        4,
        "Indicadores práticos de medição da Academia",
        ["Indicador (KPI)", "Objetivo"],
        [
            ["Entregas no Prazo por Sprint", "Acompanhar a previsibilidade da equipe enxuta a cada ciclo."],
            ["Defeitos Reportados pela Recepção", "Medir falhas percebidas no uso diário de cadastros, mensalidades e frequência."],
            ["Taxa de Retrabalho", "Identificar falhas de entendimento de requisitos com gestores e educadores físicos."],
            ["Tempo Médio de Correção de Falhas", "Garantir resposta rápida a problemas operacionais sem travar novas entregas."],
        ],
    )

    # 6 Análise Comparativa Final
    doc.add_heading("6 ANÁLISE COMPARATIVA FINAL (SEI UNIRV VS. ACADEMIA DE TERCEIRA IDADE)", level=2)
    adicionar_paragrafo_abnt(
        doc,
        "A comparação entre os dois cenários demonstra por que um processo único não funciona para ambas as "
        "organizações. Aplicar o processo robusto do SEI na Academia geraria burocracia paralisante, "
        "consumindo o orçamento restrito da equipe enxuta em documentação excessiva. Por outro lado, "
        "aplicar o processo leve da Academia no SEI exporia a universidade a falhas críticas em picos "
        "de matrícula, inconsistências financeiras, riscos regulatórios no MEC/e-MEC e vulnerabilidades "
        "graves na LGPD (BRASIL, 2018). O Quadro 5 sintetiza as diferenças estruturais entre os dois OSSPs."
    )
    adicionar_quadro(
        doc,
        5,
        "Comparativo técnico das decisões de OSSP: SEI (UniRV) vs. Academia de Terceira Idade",
        ["Dimensão Comparada", "SEI — UniRV", "Academia de Terceira Idade"],
        [
            ["Porte e Equipe", "Grande porte; equipe multidisciplinar de TI e múltiplos setores.", "Pequeno porte; equipe enxuta de 3 a 5 desenvolvedores."],
            ["Ciclo de Vida", "Ágil-híbrido em Sprints + Kanban para sustentação.", "Scrum enxuto / Iterativo-incremental."],
            ["Rigor ETVX", "Formal, com testes de carga, dupla revisão e homologação.", "Simplificado, focado em usabilidade, acessibilidade e privacidade."],
            ["Foco LGPD", "Dados pessoais, acadêmicos e financeiros em larga escala.", "Dados sensíveis de saúde (Art. 11): anamnese e atestados."],
            ["PAL e Artefatos", "Completa (matriz de rastreabilidade, plano de rollback, termos).", "Enxuta (Histórias de Usuário e checklists objetivos)."],
            ["Métricas (KPIs)", "SLA >= 99,9%, MTTR, defeitos pós-deploy, retrabalho, satisfação.", "Entregas por Sprint, defeitos da recepção, retrabalho, tempo de correção."],
            ["Índice de Rigor (IRP)", "T=3, C=3, R=3, K=3 -> IRP = 3,00 (Nível Alto).", "T=1, C=2, R=2, K=2 -> IRP = 1,75 (Nível Moderado)."],
        ],
    )
    adicionar_paragrafo_abnt(
        doc,
        "A Tabela 1 apresenta o comparativo numérico do cálculo do Índice de Rigor de Processo (IRP) "
        "entre os dois sistemas."
    )
    adicionar_tabela_ibge(
        doc,
        1,
        "Comparativo numérico do cálculo do IRP (SEI vs. Academia de Terceira Idade)",
        ["Dimensão (Peso)", "SEI — UniRV", "Academia", "Diferença"],
        [
            ["T — Tamanho / Escala (0,25)", "3 (0,75)", "1 (0,25)", "-0,50"],
            ["C — Criticidade (0,30)", "3 (0,90)", "2 (0,60)", "-0,30"],
            ["R — Risco / Regulatório (0,25)", "3 (0,75)", "2 (0,50)", "-0,25"],
            ["K — Complexidade Técnica (0,20)", "3 (0,60)", "2 (0,40)", "-0,20"],
            ["IRP Resultante", "3,00 (Alto)", "1,75 (Moderado)", "-1,25"],
        ],
        fonte="Elaborado pelo autor (2026).",
    )
    adicionar_paragrafo_abnt(
        doc,
        "Cálculo passo a passo (Academia): utilizando a fórmula IRP = 0,25×T + 0,30×C + 0,25×R + 0,20×K "
        "com T = 1 (equipe enxuta de 3 a 5 desenvolvedores), C = 2 (impacto operacional e financeiro "
        "moderado), R = 2 (tratamento de dados sensíveis de saúde sob o Art. 11 da LGPD) e K = 2 "
        "(acessibilidade e controle de acesso), obtém-se IRP = 0,25(1) + 0,30(2) + 0,25(2) + 0,20(2) = "
        "0,25 + 0,60 + 0,50 + 0,40 = 1,75 (Nível Moderado). Em comparação ao SEI da UniRV (IRP = 3,00, "
        "Nível Alto), a diferença de 1,25 ponto justifica controles proporcionais: a Academia preserva "
        "privacidade e segurança sem adotar a burocracia pesada exigida pela escala e criticidade do SEI.",
    )

    adicionar_referencias_abnt(doc)
    doc.save("OSSP_Academia_Terceiraldade_RowanFalcao.docx")


if __name__ == "__main__":
    gerar_ossp_sei()
    gerar_ossp_academia()
    print("Documentos ABNT v1.0 regenerados com sucesso.")
