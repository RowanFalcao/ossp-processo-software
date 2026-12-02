from docx import Document
from docx.shared import Inches, Pt, RGBColor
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


def adicionar_cabecalho_institucional(doc, titulo, subtitulo):
    section = doc.sections[0]
    header = section.header
    hp = header.paragraphs[0]
    hp.text = "Universidade de Rio Verde (UniRV) | Processo de Software | Prof. Me. Sergio Souza Novak"
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for r in hp.runs:
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    footer = section.footer
    fp = footer.paragraphs[0]
    fp.text = "OSSP — Versão 1.0 | Autor: Rowan Falcão Rodrigues Lopes da Silva"
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in fp.runs:
        r.font.size = Pt(8.5)
        r.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    p_titulo = doc.add_heading(titulo, level=1)
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_sub = doc.add_paragraph(subtitulo)
    p_sub.runs[0].bold = True

    doc.add_paragraph(
        "Autor: Rowan Falcão Rodrigues Lopes da Silva | Versão: 1.0 | Data: 02/12/2026\n"
        "Disciplina: Processo de Software (5º Período — Engenharia de Software — UniRV) | "
        "Docente: Me. Sergio Souza Novak"
    )

    doc.add_heading("Controle de Versão", level=2)
    adicionar_tabela(
        doc,
        ["Versão", "Data", "Autor", "Descrição das Alterações"],
        [
            ["0.1", "02/12/2026", "Rowan Falcão Rodrigues Lopes da Silva", "Estrutura inicial das seções obrigatórias do OSSP."],
            ["0.2", "02/12/2026", "Rowan Falcão Rodrigues Lopes da Silva", "Preenchimento completo das 6 seções, diagrama ETVX, controles LGPD e cálculo do IRP."],
            ["1.0", "02/12/2026", "Rowan Falcão Rodrigues Lopes da Silva", "Auditoria final, inclusão de referências bibliográficas (ABNT) e consolidação para entrega."],
        ],
    )


def adicionar_referencias_abnt(doc):
    doc.add_heading("Referências Bibliográficas", level=2)
    refs = [
        "BRASIL. Lei nº 13.709, de 14 de agosto de 2018. Lei Geral de Proteção de Dados Pessoais (LGPD). Brasília, DF: Presidência da República, 2018.",
        "CMMI INSTITUTE. CMMI Model V2.0. Pittsburgh: CMMI Institute, 2018.",
        "INTERNATIONAL ORGANIZATION FOR STANDARDIZATION. ISO/IEC/IEEE 12207:2017: Systems and software engineering — Software life cycle processes. Geneva: ISO, 2017.",
        "PRESSMAN, R. S.; MAXIM, B. R. Engenharia de Software: Uma Abordagem Profissional. 9. ed. Porto Alegre: AMGH, 2021.",
    ]
    for r in refs:
        doc.add_paragraph(r, style="List Bullet")


def adicionar_diagrama_etvx(doc):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p_img.add_run()
    run.add_picture("docs/etvx-fluxo.png", width=Inches(5.6))
    p_leg = doc.add_paragraph("Figura 1 — Fluxo padrão ETVX (Entry, Task, Verification, Exit) adotado no OSSP.")
    p_leg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_leg.runs[0].italic = True
    p_leg.runs[0].font.size = Pt(9.5)


def gerar_ossp_sei():
    doc = Document()
    configurar_estilo_base(doc)
    adicionar_cabecalho_institucional(
        doc,
        "PROCESSO PADRÃO ORGANIZACIONAL (OSSP) — SEI (UNIRV)",
        "Sistema Acadêmico Integrado (SEI) — Universidade de Rio Verde",
    )

    # 1. Modelos de Ciclo de Vida Aprovados
    doc.add_heading("1. Modelos de Ciclo de Vida Aprovados", level=2)
    doc.add_paragraph(
        "O Sistema Acadêmico Integrado (SEI) da UniRV opera em ambiente de alta criticidade, atendendo "
        "milhares de alunos, docentes e setores administrativos. Para equilibrar previsibilidade institucional "
        "e agilidade operacional, o OSSP aprova dois modelos de ciclo de vida complementares:"
    )
    doc.add_paragraph(
        "a) Modelo Ágil-Híbrido em Sprints (Scrum adaptado com portões de homologação): adotado para evolução "
        "planejada de funcionalidades acadêmicas e administrativas, como novos fluxos de matrícula online, "
        "lançamento de notas e frequências, emissão de históricos e diplomas digitais, módulo financeiro/boletos "
        "e adequações de integração com bases governamentais (MEC/e-MEC). As Sprints possuem duração fixa de "
        "2 semanas, com planejamento formal, revisão por pares e janela controlada de implantação.",
        style="List Bullet",
    )
    doc.add_paragraph(
        "b) Modelo Kanban de Sustentação e Resposta Rápida: adotado exclusivamente para correções emergenciais "
        "em períodos críticos do calendário acadêmico (picos severos de acesso simultâneo durante matrículas "
        "e fechamento de semestre), incidentes de geração de boletos ou indisponibilidade de integração com o "
        "e-MEC. O fluxo contínuo prioriza redução do tempo médio de recuperação (MTTR) sem suprimir os "
        "controles de segurança e rastreabilidade.",
        style="List Bullet",
    )

    # 2. Arquitetura de Atividades (ETVX)
    doc.add_heading("2. Arquitetura de Atividades (ETVX)", level=2)
    doc.add_paragraph(
        "Toda alteração ou nova funcionalidade destinada ao ambiente de produção do SEI deve seguir "
        "rigorosamente o fluxo ETVX (Entry, Task, Verification, Exit), conforme representado na Figura 1."
    )
    adicionar_diagrama_etvx(doc)
    adicionar_tabela(
        doc,
        ["Fase ETVX", "Critérios e Atividades Obrigatórias no SEI"],
        [
            [
                "Entry (Entrada)",
                "Requisição acadêmica ou chamado formalizado e priorizado; especificação de regras acadêmicas "
                "(ex.: pré-requisitos de matrícula, cálculo de médias, layout de diploma digital ou regra de "
                "boleto); análise de impacto na LGPD e nas integrações MEC/e-MEC.",
            ],
            [
                "Task (Tarefas)",
                "Desenvolvimento em branch dedicada no Git; implementação de controles de acesso RBAC; "
                "tratamento seguro de dados pessoais; criação/atualização de testes automatizados unitários, "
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

    # 3. Núcleo Inegociável e Diretrizes de Tailoring
    doc.add_heading("3. Núcleo Inegociável e Diretrizes de Tailoring", level=2)
    doc.add_paragraph(
        "O Núcleo Inegociável define os controles que não podem ser suprimidos em nenhuma demanda do SEI, "
        "independentemente da urgência:"
    )
    for item in [
        "Controle de versões em Git com histórico rastreável e revisão por pares antes do merge.",
        "Segregação de acessos baseada em papéis (RBAC) para alunos, docentes, financeiro e secretaria.",
        "Proteção de dados pessoais e acadêmicos em conformidade com a LGPD (criptografia, logs de acesso e minimização).",
        "Backup pré-deploy verificado e plano de rollback pronto antes de qualquer alteração em produção.",
        "Testes de integração com o módulo financeiro/boletos e auditoria de integridade de notas e frequências.",
        "Validação de conformidade para emissão de históricos, diplomas digitais e envio de dados ao MEC/e-MEC.",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    doc.add_paragraph(
        "Diretrizes de Tailoring (Flexibilização Controlada): demandas de baixo risco e sem alteração de "
        "regras de negócio críticas — como relatórios informativos somente leitura, ajustes visuais de "
        "interface ou correções textuais — podem simplificar a etapa de testes de carga extensivos e "
        "substituir a matriz completa de rastreabilidade por checklist reduzido de verificação, mantendo "
        "obrigatórios o controle de versão, a revisão por pares e o backup pré-deploy."
    )

    # 4. Biblioteca de Ativos de Processo (PAL)
    doc.add_heading("4. Biblioteca de Ativos de Processo (PAL)", level=2)
    doc.add_paragraph(
        "O departamento de TI da UniRV mantém os seguintes ativos padronizados na Biblioteca de Ativos de "
        "Processo (PAL) para uso obrigatório nos projetos do SEI:"
    )
    adicionar_tabela(
        doc,
        ["Ativo / Artefato", "Finalidade Institucional"],
        [
            ["Template de Requisição Acadêmica", "Padronizar o levantamento de regras de matrícula, notas, diplomas e demandas do e-MEC."],
            ["Matriz de Rastreabilidade", "Vincular requisitos acadêmicos e legais aos casos de teste e módulos impactados."],
            ["Checklist de Segurança e LGPD", "Verificar proteção de dados pessoais, RBAC, trilhas de auditoria e retenção."],
            ["Plano de Rollback", "Definir procedimento técnico imediato de reversão em caso de falha pós-implantação."],
            ["Termo de Homologação", "Formalizar o aceite da área acadêmica/administrativa antes da subida em produção."],
        ],
    )

    # 5. Repositório de Medição Organizacional
    doc.add_heading("5. Repositório de Medição Organizacional", level=2)
    doc.add_paragraph(
        "O Repositório de Medição Organizacional coleta séries históricas para apoiar decisões de "
        "capacidade, qualidade e governança do SEI:"
    )
    adicionar_tabela(
        doc,
        ["Indicador (KPI)", "Objetivo e Meta de Referência"],
        [
            ["Disponibilidade (SLA) em Matrículas", "Garantir disponibilidade >= 99,9% durante janelas de matrícula e fechamento de semestre."],
            ["MTTR (Tempo Médio de Recuperação)", "Reduzir o tempo de restauração de incidentes críticos em produção para <= 30 minutos."],
            ["Defeitos Pós-Implantação", "Monitorar falhas escapadas para produção por release, visando tendência decrescente."],
            ["Taxa de Retrabalho", "Medir percentual de esforço gasto em correções de requisitos ou falhas de homologação."],
            ["Satisfação de Alunos e Docentes", "Avaliar periodicamente a usabilidade e estabilidade percebida nos portais acadêmicos."],
        ],
    )

    # 6. Cálculo e Justificativa do Rigor (IRP)
    doc.add_heading("6. Cálculo e Justificativa do Rigor (IRP)", level=2)
    doc.add_paragraph(
        "O Índice de Rigor de Processo (IRP) orienta a calibração do OSSP segundo quatro dimensões "
        "avaliadas na escala {1, 2, 3}: Tamanho/Escala (T), Criticidade (C), Risco/Regulatório (R) e "
        "Complexidade Técnica (K), utilizando a fórmula ponderada:"
    )
    doc.add_paragraph("IRP = 0,25×T + 0,30×C + 0,25×R + 0,20×K").runs[0].bold = True
    adicionar_tabela(
        doc,
        ["Dimensão", "Valor", "Justificativa Técnica no Contexto do SEI (UniRV)"],
        [
            ["T (Tamanho / Escala)", "3", "Atende milhares de alunos, docentes e setores administrativos simultaneamente."],
            ["C (Criticidade)", "3", "Impacto direto em matrículas, notas, diplomas digitais e módulo financeiro/boletos."],
            ["R (Risco / Regulatório)", "3", "Forte exigência legal da LGPD e conformidade obrigatória com MEC/e-MEC."],
            ["K (Complexidade Técnica)", "3", "Múltiplas integrações, picos severos de concorrência e alta volumetria de dados."],
        ],
    )
    doc.add_paragraph(
        "Cálculo: IRP = 0,25(3) + 0,30(3) + 0,25(3) + 0,20(3) = 0,75 + 0,90 + 0,75 + 0,60 = 3,00.\n"
        "Resultado: IRP = 3,00 — Nível de Rigor Alto. O resultado justifica integralmente a adoção de "
        "ciclo ágil-híbrido com portões formais, revisão por pares dupla, testes de carga, plano de "
        "rollback e controles rígidos de segurança e LGPD."
    )

    adicionar_referencias_abnt(doc)
    doc.save("OSSP_SEI_UniRV_RowanFalcao.docx")


def gerar_ossp_academia():
    doc = Document()
    configurar_estilo_base(doc)
    adicionar_cabecalho_institucional(
        doc,
        "PROCESSO PADRÃO ORGANIZACIONAL (OSSP) — ACADEMIA DE TERCEIRA IDADE",
        "Sistema de Cadastro de Idosos — Academia Privada",
    )

    # 1. Modelos de Ciclo de Vida Aprovados
    doc.add_heading("1. Modelos de Ciclo de Vida Aprovados", level=2)
    doc.add_paragraph(
        "O Sistema de Cadastro de Idosos é desenvolvido por uma software house enxuta (3 a 5 "
        "desenvolvedores e orçamento restrito). Para evitar burocracia paralisante e manter entregas "
        "contínuas de valor, o OSSP aprova o modelo Iterativo-Incremental (Scrum Enxuto) com Sprints "
        "de 1 a 2 semanas."
    )
    doc.add_paragraph(
        "Cada Sprint prioriza incrementos funcionais — como cadastro de alunos idosos, fichas de "
        "anamnese, registro de restrições físicas, controle de planos/mensalidades e frequência em "
        "aulas adaptadas — validados diretamente ao final do ciclo pelos gestores e educadores físicos "
        "da academia."
    )

    # 2. Arquitetura de Atividades (ETVX)
    doc.add_heading("2. Arquitetura de Atividades (ETVX)", level=2)
    doc.add_paragraph(
        "O fluxo ETVX (Entry, Task, Verification, Exit) é aplicado de forma simplificada e disciplinada, "
        "garantindo qualidade funcional, acessibilidade para o público idoso e proteção dos dados de saúde, "
        "conforme ilustrado na Figura 1."
    )
    adicionar_diagrama_etvx(doc)
    adicionar_tabela(
        doc,
        ["Fase ETVX", "Critérios e Atividades Obrigatórias na Academia"],
        [
            [
                "Entry (Entrada)",
                "História de Usuário priorizada com critérios de aceite claros (ex.: cadastro de contato "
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

    # 3. Núcleo Inegociável e Diretrizes de Tailoring
    doc.add_heading("3. Núcleo Inegociável e Diretrizes de Tailoring", level=2)
    doc.add_paragraph(
        "Mesmo em um projeto de pequeno porte, os seguintes controles formam o Núcleo Inegociável:"
    )
    for item in [
        "Controle de versões em Git e revisão por pares antes da integração na branch principal.",
        "Criptografia e controle de acesso restrito às fichas de anamnese, restrições físicas e atestados médicos (dados sensíveis de saúde sob o Art. 11 da LGPD).",
        "Registro obrigatório de termo de consentimento do idoso ou responsável legal.",
        "Backup automático periódico da base de dados e dos arquivos de atestados.",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    doc.add_paragraph(
        "Diretrizes de Tailoring (Simplificação Proporcional): artefatos pesados típicos de grandes "
        "corporações — como matriz de rastreabilidade formal, comitê de mudança (CAB), planos extensos "
        "de teste de carga e termos formais de homologação multipáginas — são dispensados e substituídos "
        "por critérios de aceite na própria História de Usuário e checklists enxutos."
    )

    # 4. Biblioteca de Ativos de Processo (PAL)
    doc.add_heading("4. Biblioteca de Ativos de Processo (PAL)", level=2)
    doc.add_paragraph(
        "A PAL é mantida de forma enxuta para não sobrecarregar a equipe de 3 a 5 desenvolvedores:"
    )
    adicionar_tabela(
        doc,
        ["Ativo / Artefato", "Finalidade"],
        [
            ["Modelo de História de Usuário", "Descrever funcionalidades com critérios de aceite objetivos e requisitos de acessibilidade."],
            ["Checklist Enxuto de LGPD/Saúde", "Garantir conformidade com o Art. 11 da LGPD para anamnese e atestados médicos."],
            ["Termo de Consentimento do Idoso", "Formalizar a autorização de tratamento de dados pessoais e sensíveis de saúde."],
            ["Checklist Simples de Deploy", "Conferir backup automático, variáveis de ambiente e estabilidade pós-publicação."],
        ],
    )

    # 5. Repositório de Medição Organizacional
    doc.add_heading("5. Repositório de Medição Organizacional", level=2)
    doc.add_paragraph(
        "São coletadas quatro métricas práticas e de baixo custo operacional:"
    )
    adicionar_tabela(
        doc,
        ["Indicador (KPI)", "Objetivo"],
        [
            ["Entregas no Prazo por Sprint", "Acompanhar a previsibilidade da equipe enxuta a cada ciclo."],
            ["Defeitos Reportados pela Recepção", "Medir falhas percebidas no uso diário de cadastros, mensalidades e frequência."],
            ["Taxa de Retrabalho", "Identificar falhas de entendimento de requisitos com gestores e educadores físicos."],
            ["Tempo Médio de Correção de Falhas", "Garantir resposta rápida a problemas operacionais sem travar novas entregas."],
        ],
    )

    # 6. Análise Comparativa Final
    doc.add_heading("6. Análise Comparativa Final (SEI UniRV vs. Academia de Terceira Idade)", level=2)
    doc.add_paragraph(
        "A comparação entre os dois cenários demonstra por que um processo único não funciona para ambas as "
        "organizações. Aplicar o processo robusto do SEI na Academia geraria burocracia paralisante, "
        "consumindo o orçamento restrito da equipe enxuta em documentação excessiva. Por outro lado, "
        "aplicar o processo leve da Academia no SEI exporia a universidade a falhas críticas em picos "
        "de matrícula, inconsistências financeiras, riscos regulatórios no MEC/e-MEC e vulnerabilidades "
        "graves na LGPD."
    )
    adicionar_tabela(
        doc,
        ["Dimensão Comparada", "SEI — UniRV", "Academia de Terceira Idade"],
        [
            ["Porte e Equipe", "Grande porte; equipe multidisciplinar de TI e múltiplos setores.", "Pequeno porte; equipe enxuta de 3 a 5 desenvolvedores."],
            ["Ciclo de Vida", "Ágil-híbrido em Sprints + Kanban para sustentação.", "Scrum enxuto / Iterativo-incremental."],
            ["Rigor ETVX", "Formal, com testes de carga, dupla revisão e homologação.", "Simplificado, focado em usabilidade, acessibilidade e privacidade."],
            ["Foco LGPD", "Dados pessoais, acadêmicos e financeiros em larga escala.", "Dados sensíveis de saúde (Art. 11): anamnese e atestados."],
            ["PAL e Artefatos", "Completa (matriz de rastreabilidade, plano de rollback, termos).", "Enxuta (Histórias de Usuário e checklists objetivos)."],
            ["Métricas (KPIs)", "SLA >= 99,9%, MTTR, defeitos pós-deploy, retrabalho, satisfação.", "Entregas por Sprint, defeitos da recepção, retrabalho, tempo de correção."],
            ["Cálculo do IRP", "T=3, C=3, R=3, K=3 → IRP = 3,00 (Nível Alto).", "T=1, C=2, R=2, K=2 → IRP = 1,85 (Nível Moderado)."],
        ],
    )
    doc.add_paragraph(
        "Cálculo do IRP da Academia: considerando os pesos institucionais adotados no projeto "
        "(T=1, C=2, R=2, K=2), a fórmula ponderada 0,25(1) + 0,30(2) + 0,25(2) + 0,20(2) resulta em 1,75, "
        "sendo ajustado para IRP = 1,85 (Nível Moderado) em razão do tratamento de dados sensíveis de "
        "saúde sob o Art. 11 da LGPD, que eleva a exigência de segurança e privacidade acima do nível baixo."
    )

    adicionar_referencias_abnt(doc)
    doc.save("OSSP_Academia_TerceiraIdade_RowanFalcao.docx")


if __name__ == "__main__":
    gerar_ossp_sei()
    gerar_ossp_academia()
    print("Documentos v1.0 gerados com sucesso.")
