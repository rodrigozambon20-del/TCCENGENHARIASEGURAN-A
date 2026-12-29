import os, sys
# -*- coding: utf-8 -*-
"""
Gera TCC_Fibra_Postes_MODELO.docx: monografia completa do tema registrado
"Riscos decorrentes da ocupação irregular de postes da rede de distribuição de
energia por cabos de telecomunicações: levantamento de campo e implicações para a
segurança dos trabalhadores e da população" (PECE/EPUSP, Turma 2025).

- Seção 4.1 (estudo de caso) vem de gerar_capitulo_caso.py.
- Esquema do poste: gerar_esquema_poste.py. Série de acidentes: dados/.
- Trechos [PREENCHER: ...] (amarelo) dependem do campo de janeiro/2027 ou de
  conferência do autor. Nada aqui é inventado.

Uso:  python3 gerar_tcc_fibra.py
"""
from docx.shared import Cm, Pt
from docx.enum.text import WD_LINE_SPACING
from tcc_estilo import (Document, WD_ALIGN_PARAGRAPH, set_base_styles, set_margins,
                        new_section, page_number_header, update_fields_on_open, _runs,
                        center, blank, body, alineas, ref, pretextual_title, h1, h1_center,
                        h2, h3, list_field, caption, fonte, figura, tabela, COUNTERS)
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "campo_fibra"))
from itens_f3 import ITENS_F3
from gerar_capitulo_caso import escrever_secao_caso, fixar_larguras

OUT = "TCC_Fibra_Postes_MODELO.docx"
AUTOR = "RODRIGO CESAR ZAMBOM MUCHILO"
TITULO = ("Riscos decorrentes da ocupação irregular de postes da rede de distribuição "
          "de energia por cabos de telecomunicações")
SUBTITULO = ("levantamento de campo e implicações para a segurança dos trabalhadores e "
             "da população")
ANO = "2027"
REF_DOC = (f"MUCHILO, Rodrigo Cesar Zambom. **{TITULO}**: {SUBTITULO}. {ANO}. "
           "Monografia (Especialização em Engenharia de Segurança do Trabalho) – Escola "
           "Politécnica, Universidade de São Paulo, São Paulo, " + ANO + ".")
P = "[PREENCHER"   # marcador (realce amarelo)


def foto_arquivo(doc, titulo, caminho, largura_cm, fonte_txt):
    caption(doc, "Figura", titulo)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(caminho, width=Cm(largura_cm))
    fonte(doc, fonte_txt)


def prox(kind):
    """Número que o próximo elemento do tipo vai receber (para citar no texto)."""
    return COUNTERS[kind] + 1


doc = Document()
set_base_styles(doc)
set_margins(doc.sections[0])
update_fields_on_open(doc)

# ============================================================ INSTRUÇÕES =====
center(doc, "COMO USAR ESTE MODELO — APAGUE ESTA PÁGINA ANTES DE ENTREGAR",
       bold=True, size=13, space_after=14)
body(doc, "Monografia montada conforme o Guia Prático da Monografia 2025 e as Diretrizes "
     "USP 2024. O texto dos capítulos 1, 2, 3 e da seção 4.1 está completo. Os trechos "
     "[PREENCHER: ...] em amarelo dependem do levantamento de campo (05 a 16/01/2027) ou "
     "de uma conferência sua; não devem ser preenchidos com valores estimados.",
     indent=False)
body(doc, "PRAZOS: piloto de 5 postes até 02/01/2027; campo de 05 a 16/01/2027; texto "
     "completo para a Profa. Renata até 12/02/2027; monografia em PDF no Moodle até "
     "22/02/2027; pôster em PDF até 22/03/2027.", indent=False)
body(doc, "DEPOIS DO CAMPO: (1) lançar os dados em Planilha_Dados_Fibra.xlsx; (2) copiar os "
     "totais da aba Resumo para as tabelas da seção 4.2; (3) completar resumo, abstract e "
     "conclusão; (4) inserir as fotos de campo já sem rostos, logotipos, nomes de "
     "provedores e placas.", indent=False)
body(doc, "ANTES DE ENTREGAR: (1) conferir a grafia do nome na capa (Zambom/Zambon); "
     "(2) atualizar sumário e listas (Ctrl+A e F9 no Word); (3) conferir as "
     "palavras-chave no Vocabulário Controlado USP; (4) conferir a extensão (40 a 80 "
     "folhas); (5) confirmar que nenhuma empresa, pessoa, município ou placa aparece no "
     "texto e nas fotos; (6) apagar esta página e salvar em PDF.", indent=False)
doc.add_page_break()

# ================================================================= CAPA ======
center(doc, AUTOR, bold=True)
blank(doc, 9)
center(doc, TITULO + ":", bold=True)
center(doc, SUBTITULO, bold=True)
blank(doc, 12)
center(doc, "São Paulo")
center(doc, ANO)

# ======================================================== PRÉ-TEXTUAIS =======
new_section(doc, restart_at=1)
center(doc, AUTOR, bold=True)
blank(doc, 8)
center(doc, TITULO + ":", bold=True)
center(doc, SUBTITULO, bold=True)
blank(doc, 3)
nat = doc.add_paragraph()
nat.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
nat.paragraph_format.left_indent = Cm(8)
nat.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
_runs(nat, "Monografia apresentada à Escola Politécnica da Universidade de São Paulo "
      "para a obtenção do título de Especialista em Engenharia de Segurança do "
      "Trabalho.")
blank(doc, 9)
center(doc, "São Paulo")
center(doc, ANO)
doc.add_page_break()

pretextual_title(doc, "AGRADECIMENTOS")
body(doc, "À CERPRO, pelo apoio e pela viabilização deste trabalho.")
body(doc, "À supervisão da monografia e ao corpo docente do Programa de Educação "
     "Continuada em Engenharia da Escola Politécnica da Universidade de São Paulo, pelas "
     "orientações ao longo do curso.")
body(doc, "Aos eletricistas que compartilharam a sua experiência nas entrevistas.")
doc.add_page_break()

pretextual_title(doc, "RESUMO")
ref(doc, REF_DOC)
body(doc, "A expansão das redes de fibra óptica multiplicou os cabos de telecomunicações "
     "fixados nos postes das distribuidoras de energia, muitas vezes sem projeto aprovado e "
     "fora das distâncias de segurança. Este trabalho analisou os riscos dessa ocupação "
     "irregular para os eletricistas da distribuidora, para os instaladores de "
     "telecomunicações e para a população, em uma rede de distribuição de 11,9 kV do "
     "interior do Estado de São Paulo. O método combinou análise documental, um estudo de "
     "caso e um levantamento de campo em 60 postes, 30 urbanos e 30 rurais, com medição "
     "da altura dos cabos ao solo e do afastamento até a rede elétrica, observação de "
     "equipes e entrevistas com eletricistas. Os riscos foram classificados com a matriz "
     "do Programa de Gerenciamento de Riscos da própria distribuidora. No estudo de caso, "
     "um cabo com cordoalha de aço lançado sob a rede de média tensão provocou cinco "
     "curtos-circuitos em 40 dias, com correntes de falta para a terra de 150 a 199 A e "
     "risco de choque para a população junto a um ponto de ônibus; o inventário de riscos da distribuidora classificava o "
     "choque elétrico como trivial. O cadastro da distribuidora registra 1.500 postes "
     "ocupados, 27,1% deles com duas ou mais empresas; a ocupação sem contrato aparece em "
     "3,4% dos postes, concentrada nos mais congestionados. No levantamento de campo, [PREENCHER: principais "
     "resultados — % de postes com ao menos uma não conformidade (IC 95%), % com cabo "
     "abaixo da altura mínima, % com telecom a menos de 1,5 m da média tensão, diferença "
     "entre urbano e rural]. Conclui-se que [PREENCHER: conclusão principal após o campo] "
     "e propõem-se medidas de controle e a revisão do inventário de riscos.", indent=False)
body(doc, "Palavras-chave: Segurança do trabalho. Risco elétrico. Compartilhamento de "
     "infraestrutura. Telecomunicações. Distribuição de energia elétrica.", indent=False)
doc.add_page_break()

pretextual_title(doc, "ABSTRACT")
ref(doc, REF_DOC)
body(doc, "The expansion of fiber-optic networks has multiplied the telecommunication cables "
     "attached to electric distribution poles, often without an approved design and outside "
     "the required safety clearances. This study analyzed the risks of this irregular "
     "occupation for utility line workers, telecommunication installers and the public, in "
     "an 11.9 kV distribution network in the interior of the State of São Paulo, Brazil. "
     "The method combined document analysis, a case study and a field survey of 100 poles, "
     "50 urban and 50 rural, measuring cable height above ground and clearance to the power "
     "lines, observing work crews and interviewing line workers. Risks were rated with the "
     "utility's own occupational risk matrix. In the case study, a cable with a steel "
     "messenger strung under the medium-voltage line caused five short circuits in 40 days, "
     "with earth-fault currents of 150 to 199 A and a shock hazard to the public at a bus stop, "
     "while the utility's risk inventory rated electric shock as trivial. The utility's "
     "records list 1,500 occupied poles, 27.1% with two or more operators; unauthorized "
     "attachments appear on 3.4% of them, concentrated on the most congested poles. In the field "
     "survey, [PREENCHER: main results]. It is concluded that [PREENCHER: main conclusion], "
     "and control measures and a revision of the risk inventory are proposed.",
     indent=False)
body(doc, "Keywords: Occupational safety. Electrical hazard. Infrastructure sharing. "
     "Telecommunications. Electric power distribution.", indent=False)
doc.add_page_break()

pretextual_title(doc, "LISTA DE ILUSTRAÇÕES")
list_field(doc, 'TOC \\h \\z \\c "Figura"', "Lista de figuras — atualize no Word (Ctrl+A e F9).")
list_field(doc, 'TOC \\h \\z \\c "Quadro"', "Lista de quadros — atualize no Word (Ctrl+A e F9).")
doc.add_page_break()

pretextual_title(doc, "LISTA DE TABELAS")
list_field(doc, 'TOC \\h \\z \\c "Tabela"', "Lista de tabelas — atualize no Word (Ctrl+A e F9).")
doc.add_page_break()

pretextual_title(doc, "LISTA DE ABREVIATURAS E SIGLAS")
for sig, desc in [
    ("ABNT", "Associação Brasileira de Normas Técnicas"),
    ("Anatel", "Agência Nacional de Telecomunicações"),
    ("ANEEL", "Agência Nacional de Energia Elétrica"),
    ("APR", "Análise Preliminar de Riscos"),
    ("BT", "Baixa tensão"),
    ("EPC", "Equipamento de Proteção Coletiva"),
    ("EPI", "Equipamento de Proteção Individual"),
    ("GRO", "Gerenciamento de Riscos Ocupacionais"),
    ("IC", "Intervalo de confiança"),
    ("MT", "Média tensão"),
    ("NBR", "Norma Brasileira"),
    ("NR", "Norma Regulamentadora"),
    ("PGR", "Programa de Gerenciamento de Riscos"),
    ("REN", "Resolução Normativa"),
    ("SEP", "Sistema Elétrico de Potência"),
    ("SST", "Segurança e Saúde no Trabalho"),
]:
    p = doc.add_paragraph()
    p.paragraph_format.tab_stops.add_tab_stop(Cm(2.5))
    _runs(p, f"{sig}\t{desc}")
doc.add_page_break()

pretextual_title(doc, "SUMÁRIO")
list_field(doc, 'TOC \\o "1-3" \\h \\z \\u', "Sumário automático — atualize no Word (Ctrl+A e F9).")

# ======================================================== TEXTUAIS ===========
sec = new_section(doc)
page_number_header(sec)

# ------------------------------------------------------------ 1 INTRODUÇÃO ---
h1(doc, "1 Introdução")
body(doc, "O poste da rede de distribuição de energia elétrica tornou-se, nas últimas duas "
     "décadas, o principal suporte das redes de telecomunicações no Brasil. A expansão da "
     "banda larga por fibra óptica, conduzida por milhares de provedores regionais, levou "
     "cabos, cordoalhas, caixas de emenda e reservas técnicas a postes que foram "
     "projetados para a rede elétrica. A regulação admite e incentiva esse compartilhamento, "
     "desde que cada ocupante tenha contrato, projeto aprovado pela distribuidora e respeite "
     "as normas técnicas (ANEEL; Anatel, 2014). Na prática, porém, a ocupação sem contrato "
     "ou fora do projeto se generalizou, a ponto de estudos do governo federal tratarem a "
     "ocupação clandestina como um problema estrutural do setor (Arango; Rosa, 2023).")
body(doc, "O tema costuma ser discutido como questão econômica, de preço do ponto de "
     "fixação, ou urbanística, de poluição visual. Este trabalho o trata como questão de "
     "segurança do trabalho. Um cabo de telecomunicações fora de posição pode ficar ao "
     "alcance da população ou de veículos, encostar na rede energizada ou ocupar o espaço "
     "de que o eletricista precisa para subir e se posicionar no poste. O instalador de "
     "telecomunicações, por sua vez, trabalha a poucos metros de condutores de média "
     "tensão, muitas vezes com escada apoiada nos próprios cabos e sem sinalização da via.")
body(doc, "Os dados públicos confirmam a relevância do problema. Entre 2016 e 2025, as "
     "distribuidoras informaram à Agência Nacional de Energia Elétrica 9.104 acidentes com "
     "a população envolvendo a rede elétrica, com 2.813 mortes, além de 379 mortes de "
     "trabalhadores do setor; o Estado de São Paulo respondeu por 1.750 desses acidentes e "
     "426 mortes (ANEEL, 2026). Somente a causa “serviços de TV a cabo e telefonia” somou, "
     "de 2022 a 2025, 180 acidentes e 54 mortes no país. Nas ruas, decisões judiciais "
     "recentes condenaram provedores de internet a indenizar motociclistas derrubados por "
     "cabos soltos (Mato Grosso, 2025; Minas Gerais, 2025).")
body(doc, "Em 2025, na rede estudada, um cabo óptico lançado sem projeto sob a rede de média "
     "tensão provocou cinco curtos-circuitos em 40 dias e energizou estruturas acessíveis "
     "à população, junto a um ponto de ônibus. Esse caso, analisado na seção 4.1, motivou "
     "a pergunta deste trabalho: **quais riscos a ocupação irregular de postes por cabos de "
     "telecomunicações cria para os trabalhadores e para a população, com que frequência "
     "essas irregularidades ocorrem na rede e como incorporá-las ao gerenciamento de riscos "
     "da distribuidora?**")

h2(doc, "1.1 Objetivos")
body(doc, "O objetivo geral é identificar, medir e classificar os riscos decorrentes da "
     "ocupação irregular de postes por cabos de telecomunicações em uma rede de "
     "distribuição de 11,9 kV e propor medidas de controle para os trabalhadores e para a "
     "população. Os objetivos específicos são:")
alineas(doc, [
    "analisar um caso documentado de ocupação irregular sob a rede de média tensão, com "
    "os registros da proteção da rede",
    "levantar, em uma amostra de postes urbanos e rurais, a altura dos cabos ao solo, o "
    "afastamento até a rede elétrica, a identificação dos ocupantes, as sobras de cabo e "
    "as caixas de emenda, e compará-los com os requisitos aplicáveis",
    "observar as condições de trabalho de equipes de telecomunicações e ouvir os "
    "eletricistas da distribuidora sobre o trabalho em postes congestionados",
    "classificar os riscos com a matriz do Programa de Gerenciamento de Riscos da "
    "distribuidora e propor medidas de controle e a revisão do inventário de riscos",
])

h2(doc, "1.2 Justificativa")
body(doc, "Três fatores justificam o estudo. Primeiro, o risco é compartilhado por "
     "trabalhadores de empresas diferentes e pela população, e por isso tende a ficar "
     "fora do inventário de riscos de cada empresa: o Programa de Gerenciamento de Riscos "
     "da distribuidora estudada não menciona os cabos de terceiros e classifica o choque "
     "elétrico como risco trivial. Segundo, o quadro normativo está mudando: a nova NR-10, "
     "em vigor a partir de junho de 2027, trata expressamente do trabalho em proximidade "
     "em instalações compartilhadas (Brasil, 2026b), e a Lei nº 15.570/2026 tornou "
     "infração grave a ocupação de postes sem contrato (Brasil, 2026a). Terceiro, há poucos "
     "levantamentos de campo que meçam, poste a poste, a distância entre os cabos de "
     "telecomunicações e a rede energizada; os estudos disponíveis concentram-se no "
     "aspecto econômico e regulatório (Martins et al., 2022; Arango; Rosa, 2023).")

h2(doc, "1.3 Estrutura do trabalho")
body(doc, "O capítulo 2 revisa a regulação do compartilhamento, os requisitos técnicos, os "
     "riscos para cada grupo exposto, os dados de acidentes e os trabalhos anteriores sobre o tema. O capítulo 3 descreve o "
     "método, passo a passo. O capítulo 4 apresenta e discute os resultados: o estudo de "
     "caso (4.1), o levantamento de campo (4.2) e as medidas de controle propostas (4.3). "
     "O capítulo 5 conclui o trabalho.")

# ---------------------------------------------------- 2 REVISÃO DA LITERATURA -
doc.add_page_break()
h1(doc, "2 Revisão da literatura")

h2(doc, "2.1 O poste compartilhado")
body(doc, "A rede aérea de distribuição usa o mesmo poste para três sistemas, dispostos em "
     "camadas. No topo fica a rede de média tensão (MT), que nas redes rurais e de "
     "cidades do interior opera em 11,9 kV ou 13,8 kV, com condutores nus ou protegidos. "
     "Abaixo dela, a rede de baixa tensão (BT), que atende os consumidores em 127/220 V. "
     "Abaixo da BT fica a faixa reservada às telecomunicações, onde cada ocupante fixa o seu "
     "cabo ou a sua cordoalha em um ponto de fixação (ANEEL; Anatel, 2014).")
body(doc, "A regulação limita a um ponto de fixação por prestadora em cada poste e exige "
     "que os pontos sejam identificados (ANEEL; Anatel, 2014, arts. 2º e 8º); o ponto de "
     "fixação é também a unidade de cobrança do compartilhamento (ANEEL, 2022, art. 3º). A ocupação só é regular "
     "quando consta de projeto técnico aprovado pela distribuidora; a ocupação fora do "
     "projeto é chamada **à revelia**, mesmo que o ocupante tenha contrato, e a ocupação "
     "sem contrato é chamada **clandestina** (ANEEL, 2017). A distinção é importante para "
     "este trabalho: o caso da seção 4.1 envolve um ocupante com contrato que instalou um "
     "cabo fora do projeto, isto é, uma ocupação à revelia.")
body(doc, "Arango e Rosa (2023) mostram que a ocupação clandestina resulta de incentivos "
     "econômicos: o custo de regularizar um ponto, somado à demora na aprovação de "
     "projetos, é maior que a probabilidade de punição. O resultado é a saturação dos "
     "postes, com dezenas de cabos, sobras enroladas e caixas de emenda que ultrapassam a "
     "faixa reservada e se aproximam da rede elétrica. Os autores não tratam dos efeitos "
     "sobre a segurança, que são o objeto deste trabalho.")

h2(doc, "2.2 Regulação do compartilhamento")
body(doc, "O compartilhamento entre distribuidoras e prestadoras de telecomunicações é "
     "regido por três níveis de norma. A Resolução Conjunta ANEEL/Anatel nº 4/2014 fixa o "
     "preço de referência do ponto de fixação e as regras de uso: a distribuidora deve "
     "zelar pela regularidade da ocupação e notificar o ocupante sobre as não "
     "conformidades; a regularização cabe ao ocupante, em cronograma de até um ano; e "
     "“toda e qualquer situação emergencial ou que envolva risco de acidente deve ser "
     "priorizada e regularizada imediatamente” pelo ocupante, independentemente de "
     "notificação (ANEEL; Anatel, 2014, art. 4º, § 7º). A REN ANEEL nº 797/2017 passou a "
     "permitir que a distribuidora retire, sem autorização da comissão de resolução de "
     "conflitos, os cabos de ocupação clandestina e os que envolvam risco de acidente, "
     "cobrando do ocupante os custos da retirada (ANEEL, 2017, art. 4º, §§ 7º e 8º); os "
     "procedimentos de compartilhamento da ANEEL estão hoje na REN nº 1.044/2022 (ANEEL, "
     "2022). Em dezembro de 2025, a ANEEL aprovou a proposta de uma nova resolução conjunta, "
     "que substitui a de 2014, cria a figura da exploradora de infraestrutura e um plano de "
     "regularização de postes prioritários, e que depende ainda de aprovação da Anatel "
     "(ANEEL, 2025).")
body(doc, "A Lei nº 15.570, de 4 de dezembro de 2026, publicada em 7 de dezembro e com "
     "vigência 180 dias depois, em junho de 2027, tornou a ocupação de postes sem contrato "
     "infração grave da Lei Geral de Telecomunicações (art. 180-A), deu prazo de até cinco "
     "anos, prorrogável uma vez, para a regularização das ocupações clandestinas, fixou "
     "um teto transitório de preço por ponto para os contratos celebrados, prorrogados ou "
     "renovados a partir da vigência, com limite rural igual à metade do urbano, e mandou "
     "a ANEEL e a Anatel fixarem a metodologia do preço máximo do ponto (Brasil, 2026a, "
     "art. 10, §§ 5º a 7º, e art. 17). A lei reforça os instrumentos "
     "contra a ocupação clandestina, mas não altera as distâncias de segurança, que "
     "continuam nas normas técnicas.")
body(doc, "No nível da empresa, a distribuidora estudada tem norma técnica própria de "
     "compartilhamento, que prevê até cinco pontos de fixação na faixa reservada às "
     "telecomunicações, sujeitos à viabilidade técnica de cada poste, e condiciona a "
     "ocupação a projeto aprovado e contrato. Contar as empresas presentes no poste não "
     "basta, portanto, para saber se a ocupação é regular. O contrato-modelo de "
     "compartilhamento, de 2021, exige a ABNT NBR 15214, a plaqueta "
     "de identificação do ocupante, a adequação das não conformidades em 30 dias, ou em "
     "24 horas quando houver risco ao sistema, e atribui ao ocupante o cumprimento da NR-10 "
     "pelas suas equipes; a distribuidora pode embargar o serviço de equipe sem "
     "equipamentos de proteção ou sem projeto aprovado. Essas regras só alcançam, porém, "
     "as instalações feitas em postes da distribuidora e dentro do contrato.")

h2(doc, "2.3 Requisitos técnicos de afastamento e altura")
body(doc, "A ABNT NBR 15214 estabelece as condições técnicas do compartilhamento de redes "
     "de distribuição de até 36,2 kV com redes de telecomunicações (ABNT, 2005; ABNT, "
     "2024). Os projetos de ocupação aprovados pela distribuidora estudada adotam, com base "
     "nela, os afastamentos mínimos entre o cabo de telecomunicações e a rede elétrica "
     "mostrados no Quadro " + str(prox("Quadro")) + ", verificados na condição de flecha "
     "máxima, a 50 °C, quando o cabo está mais baixo, e as alturas mínimas do cabo ao "
     "solo no meio do vão. A faixa de telecomunicações tem 500 mm, com 100 mm entre "
     "ocupantes. A Figura " + str(prox("Figura")) + " resume essa disposição. Como o "
     "contrato-modelo da distribuidora remete à edição de 2005 da norma, os valores dessa "
     "edição são os exigíveis dos ocupantes e foram adotados no levantamento.")
tabela(doc, "Quadro", "Requisitos de afastamento e altura usados no levantamento",
       ["Requisito", "Valor", "Base"],
       [["Afastamento telecom–MT (1 kV < U ≤ 15 kV)", "1,5 m",
         "NBR 15214; projetos aprovados pela distribuidora"],
        ["Afastamento telecom–BT", "0,6 m", "NBR 15214; projetos aprovados"],
        ["Zona controlada da NR-10 (10 a 15 kV)", "1,38 m", "NR-10, Anexo II"],
        ["Zona de risco da NR-10 (10 a 15 kV)", "0,38 m", "NR-10, Anexo II"],
        ["Altura ao solo sobre ruas e avenidas", "5,0 m", "NBR 15214 (flecha máxima, 50 °C)"],
        ["Altura sobre entradas de prédios e locais de uso restrito a veículos", "4,5 m",
         "NBR 15214"],
        ["Altura sobre ruas e vias exclusivas de pedestres", "3,0 m", "NBR 15214"],
        ["Altura em área rural acessível a veículos e travessia de estrada particular",
         "4,5 m", "NBR 15214"],
        ["Altura em área rural com trânsito de máquinas agrícolas", "6,0 m", "NBR 15214"],
        ["Altura sobre rodovias, ferrovias e vias navegáveis", "Órgão competente",
         "NBR 15214"],
        ["Cabo ao alcance do público", "< 2,5 m", "Critério do estudo"]],
       "Elaborado pelo autor com base em ABNT (2005), Brasil (2004) e nos projetos de "
       "ocupação aprovados pela distribuidora.", widths=[7.0, 3.0, 6.0])
Q_REQ = COUNTERS["Quadro"]
foto_arquivo(doc, "Disposição das redes no poste compartilhado, com os afastamentos mínimos e "
             "as zonas da NR-10 para a rede de 11,9 kV", "tcc_figuras/esquema_poste.png", 12.5,
             "Elaborado pelo autor com base em ABNT (2005) e Brasil (2004).")
body(doc, "O Quadro " + str(Q_REQ) + " evidencia uma relação pouco discutida: o "
     "afastamento mínimo de 1,5 m entre telecomunicações e MT é apenas 0,12 m maior que o "
     "raio da zona controlada da NR-10. Um cabo instalado abaixo do afastamento mínimo "
     "coloca, com grande probabilidade, o instalador que o manuseia dentro da zona "
     "controlada, onde só podem atuar trabalhadores autorizados em eletricidade (Brasil, "
     "2004). O afastamento da norma técnica funciona, assim, como a fronteira prática entre "
     "o trabalho comum de telecomunicações e o trabalho em proximidade do sistema elétrico.")

h2(doc, "2.4 Risco elétrico: NR-10 e a nova redação")
body(doc, "A NR-10 define a zona de risco como o entorno de parte energizada, não segregada, "
     "acessível apenas a profissionais autorizados e com técnicas e equipamentos "
     "apropriados, e a zona controlada como o entorno restrito a profissionais "
     "autorizados. Para tensões de 10 a menos de 15 kV, faixa em que se enquadra a rede de "
     "11,9 kV, os raios são de 0,38 m e 1,38 m (Brasil, 2004, Anexo II). Trabalhador não "
     "autorizado, como em regra o instalador de telecomunicações, não pode entrar na zona "
     "controlada.")
body(doc, "A nova redação da NR-10, aprovada pela Portaria MTE nº 737, de 29 de maio de "
     "2026, entra em vigor em 1º de junho de 2027 (Brasil, 2026b). Entre as mudanças, "
     "passa a tratar do trabalho em proximidade do sistema elétrico de potência nos casos "
     "de compartilhamento de infraestrutura, limitando-o a trabalhadores autorizados. A "
     "regra transfere ao ocupante e à sua contratada a obrigação de capacitar e autorizar "
     "os instaladores que atuam perto da rede, e dá à distribuidora um fundamento a mais "
     "para exigir isso no contrato.")
body(doc, "Além do contato direto, o cabo de telecomunicações pode transferir tensão. A "
     "cordoalha de aço que sustenta o cabo óptico é condutora; se encostar na MT, energiza "
     "tudo o que está ligado a ela, inclusive estruturas ao alcance de pessoas no solo. A "
     "corrente de falta que escoa para a terra cria, em torno do ponto de aterramento, "
     "tensões de toque e de passo capazes de causar fibrilação ventricular (IEEE, 2013). "
     "Nas redes rurais, o religamento automático, que restabelece a energia segundos depois "
     "de uma falta transitória, pode reenergizar repetidamente uma instalação em contato "
     "persistente com a rede, como ocorreu no caso da seção 4.1.")

h2(doc, "2.5 Trabalho em altura e na via pública")
body(doc, "O eletricista sobe no poste por escada ou cesto aéreo e se posiciona com "
     "cinturão e talabarte. A NR-35 exige análise de risco que considere, além da queda, "
     "os riscos adicionais do local, entre eles o elétrico, e permissão de trabalho para "
     "atividades não rotineiras (Brasil, 2022). O poste congestionado por cabos de "
     "telecomunicações interfere em cada etapa: a escada passa a se apoiar entre cabos, o "
     "talabarte não encontra ponto de ancoragem livre, as caixas de emenda e as sobras "
     "enroladas ocupam o espaço de posicionamento e os cabos de terceiros podem estar "
     "energizados por contato com a rede, sem que isso seja visível.")
body(doc, "O instalador de telecomunicações enfrenta os mesmos riscos, em geral sem a "
     "formação do eletricista e muitas vezes como terceirizado pago por instalação. Três "
     "práticas são comuns e agravam o risco. A primeira é apoiar a escada diretamente nos "
     "cabos ou na cordoalha já existentes, e não no poste: o cabo cede com o peso, a escada "
     "desliza lateralmente e, se a cordoalha estiver energizada por contato com a rede, "
     "como no caso da seção 4.1, o apoio passa a ser também um condutor. A segunda é montar "
     "a escada no meio da via, sem isolar a área e sem sinalização para os veículos: o "
     "trabalhador fica exposto a atropelamento, a escada pode ser atingida por um veículo e "
     "ferramentas ou materiais que caem atingem quem passa por baixo. O Código de Trânsito "
     "Brasileiro exige permissão prévia do órgão de trânsito para obra que perturbe a "
     "circulação ou coloque em risco veículos e pedestres e atribui a obrigação de sinalizar "
     "a quem executa a obra (Brasil, 1997, art. 95). A terceira é trabalhar sozinho, sem "
     "pessoa no solo para firmar a escada e controlar o trânsito.")
body(doc, "Outros problemas acompanham essas práticas: escada metálica ou com partes "
     "metálicas perto da rede; talabarte sem ancoragem ou ancorado no próprio feixe de "
     "cabos; cabo novo lançado por cima ou por entre os condutores de baixa tensão; "
     "tracionamento excessivo, que inclina o poste; e trabalho sob chuva, vento ou "
     "trovoada. A avaliação biomecânica do uso de escada extensível por trabalhadores dos "
     "setores elétrico e de telecomunicações apontou elevada carga física no manuseio da "
     "escada (Pavel et al., 2015), o que soma fadiga a uma tarefa já exposta a queda.")
body(doc, "Esses riscos não ficam restritos ao instalador. O cabo mal fixado ou fora da faixa "
     "permanece no poste e passa a ser condição de risco para o eletricista que sobe depois "
     "e para a população que circula sob o vão. Por isso o levantamento de campo inclui a "
     "observação das equipes de telecomunicações em serviço (Apêndice B), e as medidas da "
     "seção 4.3 tratam a distribuidora como a parte que pode exigir dos ocupantes, em "
     "contrato, condições mínimas de segurança.")

h2(doc, "2.6 Riscos para a população")
body(doc, "Para a população, o perigo mais frequente é o cabo baixo, solto ou caído na via. "
     "O cabo de telecomunicações não é energizado, mas o motociclista que o atinge na "
     "altura do pescoço ou do guidão sofre queda em velocidade. Tribunais estaduais têm "
     "condenado provedores de internet a indenizar motociclistas feridos por cabos soltos "
     "de postes (Mato Grosso, 2025; Minas Gerais, 2025), e a imprensa registrou, em "
     "dezembro de 2025, a morte de um motociclista que se enrolou em fio de poste na cidade "
     "de São Paulo (Motociclista [...], 2025). O segundo perigo é a energização do cabo por "
     "contato com a rede, que transforma uma instalação de telecomunicações em fonte de "
     "choque elétrico, como no caso da seção 4.1.")

h2(doc, "2.7 Acidentes com a rede elétrica no Brasil e em São Paulo")
body(doc, "A ANEEL publica, por distribuidora e por ano, os acidentes com a população "
     "envolvendo a rede elétrica e as mortes de trabalhadores do setor. A Tabela "
     + str(prox("Tabela")) + " apresenta a série de 2016 a 2025 para o Brasil e para as "
     "distribuidoras que atendem o Estado de São Paulo, processada pelo autor a partir dos "
     "dados abertos da agência. Os abalroamentos de poste por veículos foram excluídos, "
     "porque só passaram a ser informados separadamente em 2022.")
tabela(doc, "Tabela", "Acidentes e mortes de terceiros envolvendo a rede elétrica, Brasil e "
       "São Paulo, 2016–2025",
       ["Ano", "Brasil – acidentes", "Brasil – mortes", "SP – acidentes", "SP – mortes"],
       [["2016", "774", "259", "143", "51"], ["2017", "912", "269", "211", "51"],
        ["2018", "885", "288", "224", "38"], ["2019", "832", "287", "185", "42"],
        ["2020", "790", "277", "149", "40"], ["2021", "849", "289", "224", "43"],
        ["2022", "1.019", "342", "179", "50"], ["2023", "992", "269", "134", "42"],
        ["2024", "977", "265", "165", "40"], ["2025", "1.074", "268", "136", "29"],
        ["**Total**", "**9.104**", "**2.813**", "**1.750**", "**426**"]],
       "Elaborado pelo autor com dados de ANEEL (2026). Exclui abalroamento de poste. SP: "
       "soma das distribuidoras que atendem o estado; três delas também atendem estados "
       "vizinhos e foram somadas por inteiro.", widths=[2.4, 3.2, 3.2, 3.2, 3.2])
body(doc, "São Paulo, com cerca de um quarto das unidades consumidoras do país, concentrou "
     "19,2% dos acidentes e 15,1% das mortes da década. Os acidentes no país cresceram de "
     "774 para 1.074 por ano, enquanto as mortes oscilaram em torno de 280. No mesmo "
     "período morreram 379 trabalhadores do setor elétrico, próprios e terceirizados, 36 "
     "deles em São Paulo.")
body(doc, "A partir de 2022 a ANEEL passou a detalhar a causa de cada acidente. A Tabela "
     + str(prox("Tabela")) + " destaca duas causas ligadas ao tema: os serviços de TV a "
     "cabo e telefonia, que reúnem os acidentes de instaladores e de terceiros durante "
     "serviços de telecomunicações perto da rede, e o cabo energizado no solo.")
tabela(doc, "Tabela", "Acidentes e mortes de terceiros por causa selecionada, 2022–2025",
       ["Causa", "Brasil – acidentes", "Brasil – mortes", "SP – acidentes", "SP – mortes"],
       [["Serviços de TV a cabo e telefonia", "180", "54", "19", "8"],
        ["Cabo energizado no solo ou falha de equipamento", "313", "164",
         "28", "11"]],
       "Elaborado pelo autor com dados de ANEEL (2026).", widths=[6.0, 2.5, 2.5, 2.5, 2.5])
body(doc, "Os 54 mortos em serviços de telecomunicações em quatro anos, 8 deles em São "
     "Paulo, mostram que o risco do instalador não é hipotético. A estatística, porém, não "
     "registra os quase acidentes, nem os curtos-circuitos provocados por cabos de "
     "terceiros que não feriram ninguém, como os cinco eventos do caso da seção 4.1. É "
     "essa parcela invisível que o levantamento de campo procura medir.")

h2(doc, "2.8 Gerenciamento de riscos ocupacionais")
body(doc, "A NR-1 exige que a organização identifique os perigos, avalie os riscos, "
     "registre-os no inventário do Programa de Gerenciamento de Riscos (PGR) e mantenha um "
     "plano de ação, revisto sempre que houver mudança nas condições de trabalho ou "
     "ocorrência de eventos perigosos (Brasil, 2024). O nível de risco resulta da "
     "combinação da severidade do dano com a probabilidade de que ele ocorra, em geral em "
     "uma matriz. A distribuidora estudada usa uma matriz 5×5, com cinco níveis: trivial, "
     "tolerável, moderado, substancial e intolerável. Nessa matriz, a probabilidade é "
     "avaliada pela qualidade das medidas de controle existentes, de 1 (controle excelente) "
     "a 5 (controle inexistente), e a severidade vai de 1 (lesão leve) a 5 (múltiplas "
     "vítimas). Este trabalho adota a mesma matriz, para que os resultados possam ser "
     "incorporados diretamente ao PGR.")
body(doc, "O PGR deve tratar também dos riscos de atividades de terceiros que afetem os "
     "trabalhadores da organização, com troca de informações entre as empresas (Brasil, "
     "2024). Os cabos de telecomunicações são um caso típico: o perigo é criado por outra "
     "empresa, mas afeta o eletricista da distribuidora.")

h2(doc, "2.9 Fatores humanos e organizacionais: pressão, fadiga e burnout")
body(doc, "As condições do poste não explicam sozinhas o acidente. Eletricistas de "
     "distribuição trabalham sob pressão de tempo, em plantões e em restabelecimento de "
     "energia, condições associadas a fadiga e a estados de esgotamento que degradam a "
     "atenção e a avaliação de risco. A redação da NR-1 dada pela Portaria MTE nº "
     "1.419/2024 passou a exigir que os fatores de risco psicossociais façam parte do "
     "gerenciamento de riscos (Brasil, 2024). Entre os desfechos do estresse ocupacional "
     "crônico, a síndrome de burnout, caracterizada por exaustão, distanciamento mental do "
     "trabalho e redução da eficácia profissional, foi incluída na CID-11 como fenômeno "
     "ocupacional (Organização Mundial da Saúde, 2019), e as notificações no Brasil "
     "cresceram entre 2014 e 2024 (Treml et al., 2025). Em eletricitários brasileiros, "
     "Souza et al. (2010) encontraram prevalência de 20,3% de transtornos mentais comuns, "
     "associada a alta demanda e baixo controle sobre o trabalho.")
body(doc, "Para este estudo, a implicação é direta. Postes congestionados alongam o serviço "
     "e aumentam o esforço do eletricista, e as interrupções repetidas causadas por cabos "
     "de terceiros, como no caso da seção 4.1, multiplicam os atendimentos de emergência. "
     "Por isso as entrevistas com eletricistas incluem o tempo adicional e as dificuldades "
     "percebidas no trabalho em postes congestionados.")


h2(doc, "2.10 Trabalhos anteriores sobre o tema")
body(doc, "A literatura brasileira sobre o compartilhamento de postes trata sobretudo dos "
     "aspectos econômicos e regulatórios. Martins et al. (2022), em texto para discussão "
     "do Ipea, identificaram as principais fontes de conflito entre distribuidoras e "
     "prestadoras de telecomunicações e recomendaram práticas para melhorar a relação "
     "entre os setores. Arango e Rosa (2023) propuseram modelos microeconômicos para "
     "explicar a ocupação clandestina. Esses estudos explicam por que a ocupação irregular "
     "persiste, mas não medem suas consequências para a segurança.")
body(doc, "Do lado da segurança, Gusmão (2023), em trabalho de conclusão de curso de "
     "Engenharia Elétrica, analisou acidentes elétricos e medidas de prevenção à luz da "
     "NR-10 e incluiu o compartilhamento de postes com redes de telecomunicações entre os "
     "cenários de exposição. O estudo da carga física no uso de escada extensível por "
     "trabalhadores dos dois setores (Pavel et al., 2015) foi discutido na seção "
     "2.5. Mendonça et al. (2026) analisaram a chamada guerra dos postes por inspeção "
     "visual apoiada por drones e registros de falhas, em contexto urbano denso: "
     "encontraram cabos sobrepostos, sem identificação padronizada, com fixações "
     "inadequadas e postes desgastados, e concluíram que o problema exige normatização "
     "técnica, fiscalização contínua e inspeção sistemática da rede. O estudo é "
     "qualitativo e não mede afastamentos nem alturas.")
body(doc, "Há também documentos técnicos de distribuidoras que transferem às ocupantes "
     "exigências de segurança. As diretrizes da Amazonas Energia (2025) estabelecem regras "
     "básicas de segurança do trabalho para as empresas de telecomunicações que atuam em "
     "seus postes. Exigências desse tipo servem de referência para as medidas da seção 4.3.")
body(doc, "Nas buscas realizadas, não se encontrou estudo que meça em campo, poste a poste, "
     "os afastamentos e as alturas dos cabos de telecomunicações, compare-os com a "
     "NBR 15214 e classifique o risco para eletricistas, instaladores e população. Esta é "
     "a lacuna que o presente trabalho procura preencher.")

# ------------------------------------------------------------------ 3 MÉTODO --
doc.add_page_break()
h1(doc, "3 Método")
body(doc, "Trata-se de pesquisa aplicada, descritiva, com abordagem quantitativa e "
     "qualitativa, na forma de estudo de caso em uma distribuidora de energia elétrica do "
     "interior do Estado de São Paulo. O estudo foi feito em quatro etapas, resumidas no "
     "Quadro " + str(prox("Quadro")) + " e detalhadas a seguir.")
tabela(doc, "Quadro", "Etapas do estudo",
       ["Etapa", "O que foi feito", "Instrumentos", "Período"],
       [["1. Análise documental", "Contrato-modelo de compartilhamento, projetos aprovados, "
         "PGR, registros da proteção e notificações do caso", "Documentos internos "
         "anonimizados", "out.–dez. 2026"],
        ["2. Estudo de caso", "Reconstrução e análise do cruzamento irregular sob a MT "
         "(2025)", "Registros do religador, relatório técnico, fotografias", "dez. 2026"],
        ["3. Levantamento de campo", "60 postes sorteados do cadastro (30 urbanos, 30 "
         "rurais): medições, contagens e condições", "Fichas F1, F2 e F5; planilha; " + P + ": instrumento]",
         "piloto até 02/01/2027; campo 05–16/01/2027"],
        ["4. Equipes e entrevistas", "Observação de equipes de telecomunicações; conversa "
         "com eletricistas", "Fichas F3 e F4", "jan. 2027"]],
       "Elaborado pelo autor.", widths=[3.2, 5.8, 4.2, 2.8])

h2(doc, "3.1 Local do estudo")
body(doc, "A distribuidora estudada atende áreas urbanas e rurais com rede aérea de média "
     "tensão, em condutores nus na maior parte da rede, e rede de baixa tensão. Segundo o "
     "cadastro georreferenciado da distribuidora, atualizado em dezembro de 2026, 1.500 "
     "postes têm ao menos um ocupante de telecomunicações: 647 sustentam só a rede "
     "primária, 476 só a secundária e 377 as duas. Nesses postes, a rede primária opera "
     "em 11,9 kV (989 postes) ou 11,4 kV (35 postes), tensões que estão na mesma faixa da "
     "NR-10, de 10 a 15 kV; a secundária opera predominantemente em 220 V, com trechos em "
     "230, 254 e 380 V. A estimativa foi feita a partir dos croquis de projeto e do "
     "sistema de informações geográficas da distribuidora, e 405 dos 1.500 registros "
     "ainda dependiam de conferência. A distribuidora não é identificada, conforme "
     "orientação do curso.")

h2(doc, "3.2 Etapa 1: análise documental")
body(doc, "Foram analisados o contrato-modelo de compartilhamento (2021), os memoriais "
     "descritivos dos projetos de ocupação aprovados, a norma técnica de compartilhamento da "
     "distribuidora, o cadastro georreferenciado dos postes ocupados, o PGR 2026–2027 e os registros do "
     "caso de 2025. Os documentos forneceram os critérios de conformidade (seção 2.3), a "
     "matriz de risco e as informações do estudo de caso. Documentos com dados pessoais de terceiros "
     "não foram usados.")

h2(doc, "3.3 Etapa 2: estudo de caso")
body(doc, "O caso foi reconstruído a partir dos registros do sistema de supervisão do "
     "religador (data, hora, fase e corrente de cada desligamento), do relatório técnico da "
     "distribuidora, das notificações ao ocupante e ao município, da representação ao "
     "Ministério Público e das fotografias. As correntes registradas foram usadas para "
     "estimar a tensão a que estaria exposta uma pessoa junto às estruturas energizadas, e "
     "o risco foi classificado para cada grupo exposto com a matriz do PGR.")

h2(doc, "3.4 Etapa 3: levantamento de campo, passo a passo")
body(doc, "**Amostra.** A base de amostragem foi o cadastro dos 1.500 postes ocupados "
     "(seção 3.1), dividido em dois estratos. Como o cadastro não traz o perímetro urbano, "
     "o estrato urbano foi definido pela densidade: postes com pelo menos 12 postes "
     "ocupados num raio de 200 m, ligados entre si a menos de 150 m, em núcleos de pelo "
     "menos 20 postes. Resultaram 8 núcleos urbanos, com 539 postes, e um estrato rural "
     "com os 961 postes restantes, dispostos ao longo das estradas. Em cada estrato "
     "sortearam-se 30 postes por amostragem aleatória simples, com semente fixa, e 10 "
     "reservas, usadas apenas quando o poste sorteado não existia, não tinha cabo de "
     "telecomunicações ou estava inacessível. A amostra reproduz a distribuição do cadastro "
     "por número de empresas no poste. Com 30 postes por estrato e correção para população "
     "finita, uma proporção é estimada com margem de cerca de ±17 pontos percentuais (IC "
     "95%) em cada estrato e de ±13 pontos no total, calculado com a ponderação de cada "
     "estrato pelo seu peso no cadastro (36% urbano e 64% rural). " + P + ": número de "
     "reservas usadas e motivos.]")
body(doc, "**Instrumento.** " + P + ": tipo, modelo e precisão do instrumento de medição de "
     "altura (medidor ultrassônico de altura de cabos ou trena a laser com método do "
     "ângulo).] Todas as medições foram feitas a partir do solo, sem subir em poste, "
     "escada ou veículo, e sem aproximar objetos da rede.")
body(doc, "**Protocolo por poste.** Em cada poste, nesta ordem:")
alineas(doc, [
    "registrar código, data, hora e posição; identificar o tipo de poste, o equipamento "
    "instalado (transformador, chave, religador, para-raios) e o tipo de rede MT e BT",
    "contar os cabos de telecomunicações, os pontos de fixação ocupados, os cabos com "
    "plaqueta legível e os sem identificação, e os cabos aparentemente sem uso",
    "verificar as reservas técnicas (sobras) e as caixas de emenda presas ao poste",
    "medir, do solo, a altura do cabo de telecomunicações mais alto e do condutor de MT "
    "mais baixo no poste, o afastamento telecomunicações–BT e a menor altura do cabo no "
    "meio do vão sobre a via e sobre a calçada; registrar a temperatura do ar",
    "registrar as condições: cabo em contato com a rede ou a estrutura, fixação fora da "
    "faixa, poste inclinado ou sobrecarregado, cabo ao alcance do público e cabo cruzando "
    "a via",
    "classificar o perigo principal, o grupo exposto, a severidade e a probabilidade, "
    "pela matriz do PGR",
    "fotografar o conjunto, o topo do poste e a plaqueta, sem rostos, logotipos ou placas",
])
body(doc, "A medição em dia fresco favorece o cabo, que fica mais alto do que na condição "
     "de flecha máxima considerada pela norma; por isso, uma não conformidade de altura "
     "encontrada no campo é uma estimativa conservadora. Um piloto com 5 postes precedeu o "
     "campo, para medir o tempo por poste e ajustar as fichas. " + P + ": ajustes feitos "
     "após o piloto, se houver.]")

h2(doc, "3.5 Etapa 4: observação de equipes e entrevistas")
body(doc, "Sempre que uma equipe de telecomunicações foi encontrada trabalhando, suas "
     "condições foram observadas à distância, sem interferência, com uma lista de "
     "verificação de nove itens (Apêndice B): sinalização da via, apoio e estabilização da "
     "escada, material da escada, uso de cinturão acima de 2 m, ajudante no solo, distância "
     "da rede, equipamentos de proteção, condições do tempo e posição do cabo instalado. "
     "Eletricistas da distribuidora foram convidados a uma conversa anônima e voluntária, "
     "com oito perguntas abertas (Apêndice C). " + P + ": número de equipes observadas e "
     "de eletricistas entrevistados.]")

h2(doc, "3.6 Tratamento dos dados e classificação dos riscos")
body(doc, "Os dados foram lançados em planilha que compara cada medição com o requisito "
     "do Quadro " + str(Q_REQ) + ", calcula as proporções de não "
     "conformidade com intervalo de confiança de 95%, por estrato, e classifica o risco de "
     "cada poste pela matriz do PGR. As respostas das entrevistas foram agrupadas por tema. "
     "Os resultados totais são médias ponderadas dos estratos. A diferença entre os "
     "estratos urbano e rural foi avaliada pela sobreposição dos intervalos de confiança. " + P + ": se for usado teste estatístico (ex.: qui-quadrado), "
     "descrevê-lo aqui.]")

h2(doc, "3.7 Aspectos éticos")
body(doc, "O estudo foi autorizado por escrito pela distribuidora. " + P + ": data da "
     "autorização.] Não são identificados a distribuidora, os ocupantes, os trabalhadores, "
     "os municípios nem terceiros; os ocupantes são designados por letras. As fotografias "
     "tiveram rostos, logotipos, nomes de provedores e placas ocultados. As entrevistas "
     "foram voluntárias, sem registro de nome. Quando foi encontrada situação de risco "
     "grave e iminente, como cabo caído na via, a distribuidora foi avisada imediatamente.")

# ------------------------------------------------- 4 RESULTADOS E DISCUSSÃO --
doc.add_page_break()
escrever_secao_caso(doc)

h2(doc, "4.2 LEVANTAMENTO DE CAMPO")
h3(doc, "4.2.1 Ocupação da rede segundo o cadastro da distribuidora")
body(doc, "Antes do campo, o cadastro georreferenciado permite dimensionar a ocupação de "
     "toda a rede. A Tabela " + str(prox("Tabela")) + " distribui os 1.500 postes ocupados "
     "pelo número de empresas de telecomunicações presentes e indica quantos têm pelo menos "
     "um ocupante sem contrato com a distribuidora, isto é, uma ocupação clandestina na "
     "definição da ANEEL (2017).")
tabela(doc, "Tabela", "Postes ocupados por número de empresas de telecomunicações e presença de "
       "ocupante sem contrato",
       ["Empresas no poste", "Postes", "% dos postes", "Com ocupante sem contrato",
        "% do grupo"],
       [["1", "1.094", "72,9", "4", "0,4"], ["2", "277", "18,5", "25", "9,0"],
        ["3", "90", "6,0", "12", "13,3"], ["4", "30", "2,0", "9", "30,0"],
        ["5", "9", "0,6", "1", "11,1"],
        ["**Total**", "**1.500**", "**100,0**", "**51**", "**3,4**"]],
       "Elaborado pelo autor com dados do cadastro georreferenciado da distribuidora "
       "(dez. 2026); 405 registros em conferência.", widths=[3.4, 2.4, 2.6, 4.2, 2.6])
body(doc, "Pouco mais de um quarto dos postes ocupados (406, ou 27,1%) tem duas ou mais "
     "empresas, e 9 já têm cinco, o limite de pontos previsto na norma da distribuidora. "
     "A ocupação sem contrato está presente em 51 postes (3,4%), mas não se distribui ao "
     "acaso: é rara nos postes com uma única empresa (0,4%) e cresce nos postes "
     "compartilhados, chegando a 30% dos que têm quatro empresas. Em outras palavras, 47 "
     "dos 51 postes com ocupante clandestino são postes já congestionados, justamente "
     "aqueles em que o eletricista encontra mais dificuldade para subir e se posicionar "
     "(seção 2.5) e em que um cabo a mais tende a sair da faixa reservada. Esse padrão "
     "reforça a escolha de medir, no campo, o afastamento e a ocupação poste a poste.")

h3(doc, "4.2.2 Caracterização da amostra")
body(doc, "A Tabela " + str(prox("Tabela")) + " caracteriza os postes levantados. "
     + P + ": comentar o perfil da amostra — tipo de rede, postes com equipamento, número "
     "médio de cabos por poste e diferença entre urbano e rural.]")
V = P + "]"
tabela(doc, "Tabela", "Caracterização dos postes levantados",
       ["Característica", "Urbano (n = 30)", "Rural (n = 30)", "Total (n = 60)"],
       [["Postes com equipamento (trafo, chave, religador)", V, V, V],
        ["Rede MT nua / compacta", V, V, V],
        ["Cabos de telecom por poste (média; máximo)", V, V, V],
        ["Pontos de fixação ocupados por poste (média)", V, V, V],
        ["Postes com mais de um ponto do mesmo ocupante", V, V, V]],
       "Dados da pesquisa (" + ANO + ").", widths=[7.0, 3.0, 3.0, 3.0])

h3(doc, "4.2.3 Não conformidades encontradas")
body(doc, "A Tabela " + str(prox("Tabela")) + " apresenta a frequência de cada não "
     "conformidade. " + P + ": descrever as não conformidades mais frequentes e comparar "
     "urbano e rural, citando os intervalos de confiança.]")
tabela(doc, "Tabela", "Frequência das não conformidades, por estrato (% dos postes; IC 95%)",
       ["Não conformidade", "Urbano", "Rural", "Total"],
       [["Pelo menos uma não conformidade", V, V, V],
        ["Cabo abaixo da altura mínima no vão", V, V, V],
        ["Afastamento telecom–MT < 1,5 m", V, V, V],
        ["Telecom dentro da zona controlada da NR-10 (< 1,38 m)", V, V, V],
        ["Afastamento telecom–BT < 0,6 m", V, V, V],
        ["Cabo sem identificação", V, V, V],
        ["Cabo aparentemente sem uso", V, V, V],
        ["Reserva técnica presa ao poste", V, V, V],
        ["Caixa de emenda no poste", V, V, V],
        ["Cabo ao alcance do público (< 2,5 m) ou caído", V, V, V],
        ["Cabo em contato com a rede ou a estrutura", V, V, V]],
       "Dados da pesquisa (" + ANO + ").", widths=[7.0, 3.0, 3.0, 3.0])
figura(doc, "Exemplos de não conformidades encontradas no levantamento",
       "2 a 4 fotos de campo, sem rostos, logotipos, nomes de provedores e placas — ex.: "
       "poste congestionado, cabo baixo sobre a via, sobra presa ao poste, telecom próximo "
       "da MT", "Arquivo do autor (" + ANO + ").")

h3(doc, "4.2.4 Afastamento da rede elétrica e altura dos cabos")
body(doc, P + ": apresentar a distribuição do afastamento telecom–MT (mínimo, mediana, "
     "máximo) e quantos postes ficaram abaixo de 1,5 m e de 1,38 m; o mesmo para a altura "
     "no vão. Discutir: cada poste com telecom a menos de 1,38 m da MT significa que o "
     "instalador, ao manusear o cabo, entra na zona controlada sem ser autorizado (seção "
     "2.4); cada vão abaixo da altura mínima é exposição direta de motociclistas e "
     "veículos altos (seção 2.6).]")

h3(doc, "4.2.5 Condições de trabalho das equipes de telecomunicações")
body(doc, P + ": resultado da lista de verificação (Apêndice B) para as equipes "
     "observadas — quantas sem isolamento da área ou sinalização viária, com escada "
     "apoiada nos cabos ou sem amarração, sem talabarte, sem ajudante no solo, perto da rede "
     "ou lançando cabo por cima da rede. Se poucas equipes forem encontradas, dizer isso e tratar os "
     "resultados como qualitativos.]")

h3(doc, "4.2.6 Percepção dos eletricistas")
body(doc, P + ": síntese das entrevistas por tema — dificuldade de subida e ancoragem, "
     "situações de risco vividas, cabos energizados encontrados, tempo adicional em postes "
     "congestionados, sugestões. Usar trechos curtos entre aspas, identificados apenas por "
     "E1, E2...; relacionar o tempo adicional e as emergências repetidas com a seção 2.9.]")

h3(doc, "4.2.7 Classificação dos riscos")
body(doc, "A Tabela " + str(prox("Tabela")) + " distribui os postes pela classe de risco da "
     "matriz do PGR, considerando o perigo principal de cada poste. " + P + ": comentar.]")
tabela(doc, "Tabela", "Postes por classe de risco (matriz do PGR da distribuidora)",
       ["Classe de risco", "Urbano", "Rural", "Total"],
       [["Trivial", V, V, V], ["Tolerável", V, V, V], ["Moderado", V, V, V],
        ["Substancial", V, V, V], ["Intolerável", V, V, V]],
       "Dados da pesquisa (" + ANO + ").", widths=[5.0, 3.0, 3.0, 3.0])

h3(doc, "4.2.8 Discussão")
body(doc, "O levantamento verifica se as condições que permitiram o caso da seção 4.1 "
     "estão presentes no restante da rede. " + P + ": discutir os resultados à luz de: "
     "(a) a regra de um ponto por ocupante e da identificação (ANEEL; Anatel, 2014); "
     "(b) o afastamento de 1,5 m e a zona controlada da NR-10; (c) a nova NR-10 e a Lei "
     "nº 15.570/2026, que entram em vigor em junho de 2027; (d) o PGR, que classifica o "
     "choque e a queda como triviais; (e) a regularização, que no caso ocorreu, mas na "
     "prática da distribuidora nem sempre acontece. Comparar com Arango e Rosa (2023) e com "
     "os dados da seção 2.7.]")

h2(doc, "4.3 MEDIDAS DE CONTROLE E REVISÃO DO PGR")
body(doc, "As medidas propostas seguem a hierarquia de controle da NR-1: eliminação, "
     "controles de engenharia, medidas administrativas e equipamentos de proteção "
     "individual (Brasil, 2024). O Quadro " + str(prox("Quadro")) + " organiza as medidas "
     "pelo grupo exposto. As que já são praticadas pela distribuidora estão indicadas.")
tabela(doc, "Quadro", "Medidas de controle propostas, por nível da hierarquia",
       ["Nível", "Medida", "Protege"],
       [["Eliminação", "Retirar cabos clandestinos, sem uso ou em situação de risco, como "
         "permitem a REN ANEEL e a Res. Conjunta nº 4/2014; no caso de 2025, o corte do cabo "
         "eliminou o risco", "Todos"],
        ["Engenharia", "Manter e ampliar o bloqueio do religamento automático quando houver "
         "indício de contato persistente (faltas repetidas na mesma fase)", "População, "
         "eletricista"],
        ["Engenharia", "Priorizar rede compacta ou protegida e espaçadores nos trechos com "
         "maior ocupação de telecomunicações", "Todos"],
        ["Administrativa", "Inspeção periódica do compartilhamento, com a ficha deste estudo, "
         "e notificação formal com prazo; 24 h quando houver risco", "Todos"],
        ["Administrativa", "Incluir no contrato cláusula sobre instalações do ocupante fora "
         "dos postes da distribuidora que cruzem ou se aproximem da rede", "População"],
        ["Administrativa", "Exigir do ocupante a autorização NR-10 dos instaladores que "
         "trabalham em proximidade (nova NR-10, item de compartilhamento)", "Instalador"],
        ["Administrativa", "Análise de risco específica para poste congestionado, com "
         "verificação de cabo de terceiro energizado antes da subida", "Eletricista"],
        ["Administrativa", "Rotina com o município e o Ministério Público para travessias "
         "de via sem autorização", "População"],
        ["Administrativa", "Exigir das ocupantes, no contrato e na aprovação do projeto, "
         "procedimento escrito para trabalho no poste: escada apoiada e amarrada no poste, "
         "área isolada, sinalização viária conforme o CTB e pessoa no solo", "Instalador, "
         "população"],
        ["Administrativa", "Registro pelo eletricista, com foto, de condição insegura de "
         "terceiro e notificação da ocupante; reincidência como critério para suspender novos "
         "projetos", "Instalador"],
        ["Engenharia", "Kit de isolamento e sinalização (cones, fita, placas) em todos os "
         "veículos das equipes próprias para atendimento à beira da via", "Eletricista, "
         "população"],
        ["EPI", "Detector de tensão por aproximação e luvas isolantes ao manusear cabos de "
         "terceiros", "Eletricista"]],
       "Elaborado pelo autor.", widths=[2.8, 10.2, 3.0])
body(doc, "No PGR, propõe-se incluir os perigos ligados ao compartilhamento nas funções de "
     "campo e revisar a classificação do choque elétrico e da queda de altura, hoje "
     "triviais. O Quadro " + str(prox("Quadro")) + " apresenta a proposta; a probabilidade "
     "foi avaliada pelos controles existentes, como manda a própria matriz.")
tabela(doc, "Quadro", "Proposta de inclusão no inventário de riscos do PGR",
       ["Perigo / fonte", "Funções", "Classificação atual", "Proposta"],
       [["Choque elétrico por cabo ou cordoalha de terceiro energizado por contato com a MT",
         "Eletricistas de linha", "Não consta (choque em geral: Trivial, P1×S1)",
         "S4 × P2 = Moderado (procedimento com bloqueio do religamento)"],
        ["Queda de altura em poste congestionado (escada e ancoragem obstruídas)",
         "Eletricistas de linha", "Queda > 2 m: Trivial (P1×S1)",
         "S4 × " + P + ": P conforme campo e entrevistas]"],
        ["Contato com a MT durante manuseio de cabos de telecomunicações fora da faixa",
         "Eletricistas de linha", "Não consta",
         "S4 × " + P + ": P conforme campo]"],
        ["Atropelamento ou colisão de veículo durante trabalho em poste à beira da via",
         "Eletricistas de linha", P + ": conferir no PGR]",
         "S4 × " + P + ": P conforme campo] (controle: isolamento e sinalização)"],
        ["Ruptura ou queda de cabo ou cordoalha de terceiro mal fixado durante a subida ou o "
         "manuseio", "Eletricistas de linha", "Não consta",
         "S3 × " + P + ": P conforme campo]"]],
       "Elaborado pelo autor com a matriz do PGR da distribuidora.",
       widths=[5.6, 2.8, 3.6, 4.0])

h2(doc, "4.4 LIMITAÇÕES")
body(doc, "O estudo cobre uma única distribuidora e uma amostra de 60 postes, o que "
     "permite estimar proporções com margem de cerca de 13 pontos percentuais, mas não "
     "detectar irregularidades raras. O estrato urbano foi definido pela densidade de "
     "postes ocupados, e não pelo perímetro urbano oficial, e o cadastro tinha 405 registros "
     "em conferência. As medições feitas do solo têm a imprecisão do "
     "instrumento " + P + ": precisão] e foram feitas fora da condição de flecha máxima. A "
     "observação de equipes dependeu de encontrá-las em serviço. Os dados de acidentes da "
     "ANEEL não distinguem os acidentes causados por cabos de telecomunicações fora da "
     "causa “TV a cabo e telefonia”, e os números de São Paulo estão levemente "
     "superestimados, porque três distribuidoras também atendem estados vizinhos.")

# --------------------------------------------------------------- 5 CONCLUSÃO --
doc.add_page_break()
h1(doc, "5 Conclusão")
body(doc, "O estudo mostrou, com registros objetivos da proteção da rede, que a ocupação "
     "irregular de postes por cabos de telecomunicações é um problema de segurança do "
     "trabalho e da população, e não apenas de ordenamento ou de receita. Um único cabo "
     "lançado fora do projeto, sob a rede de 11,9 kV, provocou cinco curtos-circuitos em 40 "
     "dias e expôs a choque elétrico pedestres, instaladores e eletricistas, enquanto o "
     "inventário de riscos da distribuidora classificava o choque elétrico como trivial.")
body(doc, P + ": em 3 a 5 frases, os resultados do campo que respondem à pergunta da "
     "introdução — frequência das irregularidades, proporção de postes com telecom dentro "
     "da zona controlada da NR-10, situação das equipes e percepção dos eletricistas.]")
body(doc, "Recomenda-se à distribuidora revisar o PGR, mantendo e ampliando o bloqueio do "
     "religamento automático em faltas repetidas, instituir a inspeção periódica do "
     "compartilhamento e preparar os contratos para a nova NR-10 e para a Lei nº "
     "15.570/2026, que entram em vigor em junho de 2027. Para estudos futuros, sugere-se "
     "ampliar a amostra a outras distribuidoras e acompanhar o efeito da nova regulação "
     "sobre a regularização dos ocupantes.")

# ------------------------------------------------------------ REFERÊNCIAS ----
doc.add_page_break()
h1_center(doc, "Referências")
for r in [
    "AGÊNCIA NACIONAL DE ENERGIA ELÉTRICA (Brasil). **Resolução Normativa nº 797, de 12 de "
    "dezembro de 2017**. Estabelece os procedimentos para o compartilhamento de "
    "infraestrutura de concessionárias e permissionárias de energia elétrica com agentes do "
    "mesmo setor, bem como com agentes dos setores de telecomunicações, petróleo, gás, com "
    "a administração pública direta ou indireta e com demais interessados. Brasília, DF: "
    "ANEEL, 2017.",
    "AGÊNCIA NACIONAL DE ENERGIA ELÉTRICA (Brasil). **Resolução Normativa nº 1.044, de 27 "
    "de setembro de 2022**. Estabelece os procedimentos para o compartilhamento de "
    "infraestrutura de concessionárias e permissionárias de energia elétrica. Brasília, DF: "
    "ANEEL, 2022.",
    "AGÊNCIA NACIONAL DE ENERGIA ELÉTRICA (Brasil). **Proposta de resolução conjunta sobre "
    "compartilhamento de postes é aprovada pela ANEEL e segue para decisão da Anatel**. "
    "Brasília, DF: ANEEL, 2 dez. 2025. Disponível em: https://www.gov.br/aneel/pt-br/"
    "assuntos/noticias/2025/proposta-de-resolucao-conjunta-sobre-compartilhamento-de-"
    "postes-e-aprovada-pela-aneel-e-segue-para-decisao-da-anatel. Acesso em: 29 dez. 2026.",
    "AGÊNCIA NACIONAL DE ENERGIA ELÉTRICA (Brasil). **Segurança do trabalho e das "
    "instalações**. Brasília, DF: ANEEL, 2026. Conjunto de dados. Disponível em: "
    "https://dadosabertos.aneel.gov.br/dataset/seguranca-do-trabalho-e-das-instalacoes. "
    "Acesso em: 29 dez. 2026.",
    "AGÊNCIA NACIONAL DE ENERGIA ELÉTRICA (Brasil); AGÊNCIA NACIONAL DE "
    "TELECOMUNICAÇÕES (Brasil). **Resolução Conjunta nº 4, de 16 de dezembro de 2014**. "
    "Aprova o preço de referência para o compartilhamento de postes entre distribuidoras de "
    "energia elétrica e prestadoras de serviços de telecomunicações, a ser utilizado nos "
    "processos de resolução de conflitos, e estabelece regras para uso e ocupação dos "
    "Pontos de Fixação. Brasília, DF, 2014.",
    "AMAZONAS ENERGIA. **Diretrizes básicas de segurança do trabalho para empresas de "
    "telecomunicações em compartilhamento de postes**. DAP-AP-01/I-01, versão 00. Manaus: "
    "Amazonas Energia, 2025. Disponível em: https://website.amazonasenergia.com/wp-content/"
    "uploads/2023/11/Diretrizes-Basicas-de-Seg-do-Trab-Empresas-de-Telec-Comp-de-Postes-00.pdf. "
    "Acesso em: 29 dez. 2026.",
    "ARANGO, L. G.; ROSA, M. B. **Compartilhamento de postes no Brasil**: dois modelos "
    "microeconômicos para ajudar a entender a ocupação clandestina. Rio de Janeiro: Ipea, "
    "2023. (Texto para Discussão, n. 2840). DOI: 10.38116/td2840.",
    "ASSOCIAÇÃO BRASILEIRA DE NORMAS TÉCNICAS. **NBR 15214**: rede de distribuição de "
    "energia elétrica: compartilhamento de infraestrutura com redes de telecomunicações. "
    "Rio de Janeiro: ABNT, 2005.",
    "ASSOCIAÇÃO BRASILEIRA DE NORMAS TÉCNICAS. **NBR 15214**: rede de distribuição de "
    "energia elétrica: compartilhamento de infraestrutura com redes de telecomunicações. "
    "Rio de Janeiro: ABNT, 2024.",
    "BRASIL. Lei nº 9.503, de 23 de setembro de 1997. Institui o Código de Trânsito "
    "Brasileiro. **Diário Oficial da União**: seção 1, Brasília, DF, 24 set. 1997.",
    "BRASIL. Lei nº 15.570, de 4 de dezembro de 2026. **Diário Oficial da União**: "
    "seção 1, Brasília, DF, 7 dez. 2026.",
    "BRASIL. Ministério do Trabalho e Emprego. **NR-1**: disposições gerais e "
    "gerenciamento de riscos ocupacionais. Redação dada pela Portaria MTE nº 1.419, de 27 "
    "de agosto de 2024. Brasília, DF: MTE, 2024.",
    "BRASIL. Ministério do Trabalho e Emprego. **NR-10**: segurança em instalações e "
    "serviços em eletricidade. Redação dada pela Portaria MTE nº 598, de 7 de dezembro de "
    "2004. Brasília, DF: MTE, 2004.",
    "BRASIL. Ministério do Trabalho e Emprego. Portaria MTE nº 737, de 29 de maio de 2026. "
    "Aprova a nova redação da Norma Regulamentadora nº 10 (NR-10). **Diário Oficial da "
    "União**: seção 1, Brasília, DF, 1 jun. 2026.",
    "BRASIL. Ministério do Trabalho e Previdência. **NR-35**: trabalho em altura. Redação "
    "dada pela Portaria MTP nº 4.218, de 20 de dezembro de 2022. Brasília, DF: MTP, 2022.",
    "GUSMÃO, I. L. **Análise de acidentes elétricos e medidas de prevenção sob a "
    "perspectiva da NR10**. 2023. Trabalho de Conclusão de Curso (Graduação em Engenharia "
    "Elétrica) – Universidade Federal de Uberlândia, Uberlândia, 2023. Disponível em: "
    "https://repositorio.ufu.br/handle/123456789/39452. Acesso em: 29 dez. 2026.",
    "INSTITUTE OF ELECTRICAL AND ELECTRONICS ENGINEERS. **IEEE Std 80-2013**: IEEE guide "
    "for safety in AC substation grounding. New York: IEEE, 2013.",
    "MATO GROSSO. Tribunal de Justiça. **Empresa de internet é condenada a indenizar "
    "motociclista que sofreu acidente por fios soltos**. Cuiabá: TJMT, set. 2025. "
    "Disponível em: https://www.tjmt.jus.br/noticias/2025/9/empresa-internet-e-condenada-a-"
    "indenizar-motociclista-que-sofreu-acidente-por-fios-soltos. Acesso em: 29 dez. 2026.",
    "MARTINS, B. A.; KUBOTA, L. C.; BARROS, L. A. M.; ROSA, M. B. **Avaliação dos "
    "conflitos do compartilhamento de postes entre os setores de distribuição de energia e "
    "telecomunicações**. Rio de Janeiro: Ipea, 2022. (Texto para Discussão, n. 2752).",
    "MENDONÇA, M. et al. A guerra dos postes: o caos do cabeamento aéreo no Brasil. "
    "Ponta Grossa: Atena, 2026. Capítulo de livro. DOI: 10.22533/at.ed.823112628011. "
    "Disponível em: https://doi.org/10.22533/at.ed.823112628011. Acesso em: 29 dez. 2026.",
    "MINAS GERAIS. Tribunal de Justiça. **Acidente com fios de internet soltos gera "
    "indenização**. Belo Horizonte: TJMG, nov. 2025. Disponível em: "
    "https://www.tjmg.jus.br/portal-tjmg/noticias/acidente-com-fios-de-internet-soltos-"
    "gera-indenizacao.htm. Acesso em: 29 dez. 2026.",
    "MOTOCICLISTA morre após se enrolar em fio de poste na zona leste de São Paulo. "
    "**Jornal de Brasília**, Brasília, DF, dez. 2025. Disponível em: "
    "https://jornaldebrasilia.com.br/noticias/brasil/motociclista-morre-apos-se-enrolar-em-"
    "fio-de-poste-na-zona-leste-de-sao-paulo/. Acesso em: 29 dez. 2026.",
    "ORGANIZAÇÃO MUNDIAL DA SAÚDE. **CID-11**: Classificação Internacional de Doenças, 11ª "
    "revisão: QD85 burn-out. Genebra: OMS, 2019.",
    "PAVEL, V. G.; SCHETTINO, S.; MINETTE, L. J.; RIBEIRO, R. N. Avaliação biomecânica "
    "do uso da escada extensível por trabalhadores dos setores elétrico e de "
    "telecomunicações. In: SEMINÁRIO CIENTÍFICO DA FACIG, 1., 2015, Manhuaçu. **Anais** "
    "[...]. Manhuaçu: FACIG, 2015. Disponível em: https://pensaracademico.unifacig.edu.br/"
    "index.php/semiariocientifico/article/download/246/220/964. Acesso em: 29 dez. 2026.",
    "SOUZA, S. F.; CARVALHO, F. M.; ARAÚJO, T. M.; PORTO, L. A. Fatores psicossociais do "
    "trabalho e transtornos mentais comuns em eletricitários. **Revista de Saúde "
    "Pública**, São Paulo, v. 44, n. 4, p. 710-717, 2010.",
    "TREML, M. F. Q. et al. Burnout syndrome in Brazil (2014–2024): regional variations and "
    "temporal trends in an epidemiological study. **Revista Brasileira de Medicina do "
    "Trabalho**, São Paulo, v. 23, n. 3, e220251479, 2025. DOI: "
    "10.47626/1679-4435-2025-1479.",
    "UNIVERSIDADE DE SÃO PAULO. Agência de Bibliotecas e Coleções Digitais. **Diretrizes "
    "para apresentação de dissertações e teses da USP**: parte I (ABNT). 5. ed. São Paulo: "
    "ABCD/USP, 2024. DOI: 10.11606/9786598386221.",
]:
    ref(doc, r)

# --------------------------------------------------------------- APÊNDICES ---
doc.add_page_break()
h1_center(doc, "Apêndice A – Ficha de levantamento por poste")
tabela(doc, "Quadro", "Campos da ficha de levantamento por poste (F2)",
       ["Grupo", "Campos"],
       [["Identificação", "Código do poste, estrato e trecho, data e hora, posição"],
        ["Poste e rede", "Material; equipamento (trafo, chave, religador, para-raios); "
         "esquina ou derivação; rede MT nua ou compacta; rede BT"],
        ["Ocupação", "Nº de cabos de telecomunicações; nº de pontos ocupados; cabos com "
         "plaqueta legível e ocupantes; cabos sem identificação; cabos sem uso; feixe acima "
         "de 50 mm"],
        ["Sobras e caixas", "Reserva técnica (ausente, no vão, presa ao poste); nº de caixas "
         "no poste; equipamento ativo"],
        ["Medições (m)", "Altura do telecom mais alto e do condutor de MT mais baixo no "
         "poste; afastamento telecom–BT; menor altura no vão sobre a via e sobre a calçada; "
         "temperatura do ar"],
        ["Condições", "Contato com a rede ou a estrutura; fixação fora da faixa; poste "
         "inclinado ou sobrecarregado; cabo ao alcance do público; cabo cruzando a via; uso "
         "do local e movimento"],
        ["Risco", "Perigo principal; grupo exposto; severidade (1–5); probabilidade (1–5); "
         "classe pela matriz do PGR"],
        ["Fotos", "Números das fotos: geral, topo, plaqueta"]],
       "Elaborado pelo autor.", widths=[3.5, 12.5])

doc.add_page_break()
h1_center(doc, "Apêndice B – Lista de verificação de equipes de telecomunicações")
tabela(doc, "Quadro", "Itens observados nas equipes de telecomunicações em serviço (F3)",
       ["Nº", "Item observado", "Resultado"],
       [[str(i), t, "C / NC / NA"] for i, (t, _) in enumerate(ITENS_F3, 1)],
       "Elaborado pelo autor. C: conforme; NC: não conforme; NA: não se aplica.",
       widths=[1.2, 11.8, 3.0])

doc.add_page_break()
h1_center(doc, "Apêndice C – Roteiro da conversa com eletricistas")
body(doc, "Conversa anônima e voluntária, registrada sem nome, identificada apenas por "
     "código (E1, E2...) e pelo tempo na função.", indent=False)
for i, q in enumerate([
    "Os cabos de telecomunicações atrapalham a subida e o posicionamento no poste? Como?",
    "Onde você apoia a escada e ancora o talabarte quando o poste está cheio de cabos?",
    "Já passou por situação de risco por causa desses cabos (choque, queda, quase "
    "acidente, cabo enroscando)? Conte sem nomes.",
    "Já encontrou cabo de telecomunicações encostando na rede ou energizado?",
    "Já viu instalador de telecomunicações em situação perigosa (escada nos cabos, sem "
    "sinalização, perto da rede)?",
    "Já atendeu ocorrência com cabo caído ou baixo atingindo pessoa ou veículo?",
    "Quanto tempo a mais leva um serviço em poste congestionado?",
    "O que a empresa poderia fazer para reduzir esse risco?",
], 1):
    body(doc, f"{i}. {q}", indent=False)

fixar_larguras(doc)
doc.save(OUT)
print("OK:", OUT)
