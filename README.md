# OSSP e Governança de TI — Processo de Software (UniRV)

Repositório da disciplina **Processo de Software** (5º período de Engenharia de Software — Universidade de Rio Verde, Prof. Me. Sergio Souza Novak), contendo os artefatos oficiais das **Listas 1 e 2**.

## Visão Geral

Os documentos adotam como base teórica **CMMI v2.0 (Nível 3 — OPD)**, **ISO/IEC/IEEE 12207:2017**, **Pressman e Maxim (2021)** e **Lei nº 13.709/2018 (LGPD)**, contemplando a calibração do **Índice de Rigor de Processo (IRP)** para dois domínios distintos (Lista 1) e a resolução integral do questionário de personalização de processos e governança de TI (Lista 2).

## Entregáveis

| Arquivo no Repositório | Atividade | Escopo e Indicador | Entrega no Google Classroom |
| :--- | :--- | :--- | :--- |
| `OSSP_SEI_UniRV_RowanFalcao.docx` | Lista 1 | Sistema Acadêmico Integrado (SEI — UniRV) — **IRP 3,00 (Alto)** | Upload direto em `.docx` |
| `OSSP_Academia_TerceiraIdade_RowanFalcao.docx` | Lista 1 | Sistema de Cadastro de Idosos (Academia Privada) — **IRP 1,75 (Moderado)** | Upload direto em `.docx` |
| `Lista2_Processos_Governanca_RowanFalcao.docx` | Lista 2 | Questionário completo: **20 questões** (8 objetivas, 8 discursivas e 4 cálculos) | Converter e enviar em **PDF**, acompanhado do link deste repositório |

## Estrutura Atual do Repositório

Arquivos rastreados na branch `main` (scripts `.py`, enunciados `.pdf` e arquivos temporários são ignorados via `.gitignore`):

```text
.
├── .gitignore
├── README.md
├── docs/
│   └── etvx-fluxo.png                             # Diagrama padrão ETVX inserido nos OSSPs
├── OSSP_SEI_UniRV_RowanFalcao.docx                # Entregável 1 (Lista 1)
├── OSSP_Academia_TerceiraIdade_RowanFalcao.docx   # Entregável 2 (Lista 1)
└── Lista2_Processos_Governanca_RowanFalcao.docx   # Entregável versionado em .docx (Lista 2)
```

## Diagrama ETVX e Organização de Versionamento

- **Diagrama ETVX (`docs/etvx-fluxo.png`):** representa o fluxo padrão *Entry, Task, Verification, Exit* incorporado à Seção 2 de ambos os documentos OSSP da Lista 1.
- **Versionamento e Rastreabilidade:** o histórico do projeto segue fluxo estruturado com *Issues*, quadro Kanban, *branches* temáticas, *Pull Requests* mesclados na `main`, *commits* atômicos e *tags/releases* (`v0.1`, `v1.0` e `lista2-v1.0`) disponíveis neste repositório para consulta.

## Autor

**Rowan Falcão Rodrigues Lopes da Silva**  
Engenharia de Software — Universidade de Rio Verde (UniRV)
