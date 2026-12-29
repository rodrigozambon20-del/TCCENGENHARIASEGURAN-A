# -*- coding: utf-8 -*-
"""
Gera Capitulo_4_1_Estudo_de_Caso.docx: seção de resultados e discussão do TCC
"Riscos decorrentes da ocupação irregular de postes da rede de distribuição de
energia por cabos de telecomunicações" — caso documentado de cruzamento
irregular de cabo com cordoalha de aço sob a rede de média tensão (2025).

Fontes (internas, anonimizadas): registros do sistema de supervisão do
religador, relatório técnico da distribuidora, notificações, procedimento do
Ministério Público e fotografias. Ver campo_fibra/ACHADOS_DOCUMENTAIS.md.

Formatação: tcc_estilo.py (Guia Prático PECE 2025 / Diretrizes USP 2024).
Uso:  python3 gerar_capitulo_caso.py     Requer: pip install python-docx
Trechos [PREENCHER: ...] dependem de informação do autor (realce amarelo).
"""
from docx.shared import Cm
from tcc_estilo import (Document, WD_ALIGN_PARAGRAPH, set_base_styles, set_margins,
                        page_number_header, update_fields_on_open, body, alineas, ref,
                        h1, h1_center, h2, h3, caption, fonte, tabela, equacao, blank)

OUT = "Capitulo_4_1_Estudo_de_Caso.docx"
FIG = "caso_figuras/"

doc = Document()
set_base_styles(doc)
set_margins(doc.sections[0])
page_number_header(doc.sections[0])
update_fields_on_open(doc)


def foto(titulo, arquivo, largura_cm, fonte_txt):
    caption(doc, "Figura", titulo)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(FIG + arquivo, width=Cm(largura_cm))
    fonte(doc, fonte_txt)


# =========================================================================
h1(doc, "4 RESULTADOS E DISCUSSÃO")
body(doc, "Os resultados são apresentados em duas partes. A primeira (seção 4.1) "
     "analisa um caso real, ocorrido em 2025 na rede da distribuidora estudada, em que "
     "a instalação irregular de um cabo de telecomunicações provocou sucessivos "
     "curtos-circuitos na rede de média tensão. A segunda (seção 4.2) apresenta o "
     "levantamento de campo de 100 postes. Em ambas, os resultados são discutidos à luz "
     "da regulação do compartilhamento, das normas técnicas e das Normas "
     "Regulamentadoras.")

h2(doc, "4.1 ESTUDO DE CASO: CRUZAMENTO IRREGULAR DE CABO DE TELECOMUNICAÇÕES SOB A "
        "REDE DE MÉDIA TENSÃO")

# -------------------------------------------------------------------------
h3(doc, "4.1.1 Caracterização do local e da instalação")
body(doc, "O caso ocorreu em uma via de acesso a uma unidade industrial de grande porte, "
     "em área periurbana atendida por um alimentador trifásico de média tensão "
     "de 11,9 kV da distribuidora estudada, implantado em 2004. A via concentra o "
     "tráfego de pedestres, veículos leves e caminhões pesados que se dirigem à unidade "
     "industrial e ao distrito industrial do município, e conta com ponto de ônibus junto "
     "aos postes.")
body(doc, "Uma operadora de telecomunicações de grande porte, aqui denominada operadora "
     "A, mantém no local postes próprios, identificados com data de 2012 e fincados lado a "
     "lado com os postes da rede elétrica (Figura 1). Em 2025, a partir dessa estrutura "
     "própria, a operadora lançou um cabo óptico sustentado por cordoalha de aço que cruza "
     "a via e passa **por baixo da rede de média tensão**, sem projeto aprovado, sem "
     "responsável técnico, sem autorização do município e sem comunicação à "
     "distribuidora (Figuras 2 e 3). A operadora A tem contrato de compartilhamento com "
     "a distribuidora para outros trechos, mas essa travessia não usou postes da "
     "distribuidora e ficou, portanto, fora do contrato.")
foto("Postes da operadora A implantados ao lado do poste da rede de distribuição",
     "fig_postes_lado_a_lado.jpg", 4.2, "Acervo da distribuidora estudada (22/08/2025).")
foto("Cruzamento do cabo com cordoalha da operadora A sob a rede de média tensão, "
     "sobre a via de acesso", "fig_cruzamento_via.jpg", 6.5,
     "Acervo da distribuidora estudada (30/09/2025).")
foto("Vista do local do cruzamento a partir do poste da rede, com a via de acesso e o "
     "ponto de ônibus ao fundo", "fig_cruzamento_detalhe.jpg", 14,
     "Acervo da distribuidora estudada (09/10/2025); pessoa ao fundo desfocada pelo autor.")

# -------------------------------------------------------------------------
h3(doc, "4.1.2 Cronologia")
body(doc, "O Quadro 1 reconstrói a sequência dos fatos a partir dos registros do sistema "
     "de supervisão, do relatório técnico da distribuidora, das notificações e do "
     "procedimento instaurado pelo Ministério Público Estadual.")
tabela(doc, "Quadro", "Cronologia do caso",
       ["Data", "Fato", "Fonte documental"],
       [["21/08/2025, 17h38", "1º desligamento do religador do alimentador; equipe "
         "localiza a instalação irregular", "Sistema de supervisão; relatório técnico"],
        ["22/08/2025", "Registro fotográfico dos postes da operadora A", "Fotografias"],
        ["26/08/2025", "Relatório técnico da distribuidora documenta o risco e recomenda "
         "a retirada imediata", "Relatório técnico"],
        ["26/08/2025", "Notificação extrajudicial à operadora A; ofício ao município; "
         "representação ao Ministério Público*", "Notificação; ofícios"],
        ["04/09/2025", "Notícia de fato distribuída à Promotoria; instaurado procedimento "
         "preparatório de inquérito civil", "Portaria do Ministério Público"],
        ["05/09/2025, 17h49", "2º desligamento", "Sistema de supervisão"],
        ["29/09/2025, 15h31", "3º desligamento", "Sistema de supervisão"],
        ["30/09/2025, 14h44 e 17h47", "4º e 5º desligamentos", "Sistema de supervisão"],
        ["30/09/2025, 18h", "A distribuidora corta o cabo da operadora A; cabo e "
         "cordoalha recolhidos (Figura 4)", "Registro interno; fotografias"],
        ["Após 30/09/2025", "A operadora A regulariza a travessia", "Informação da "
         "distribuidora"],
        ["27/04/2026", "Distribuidora responde ao Ministério Público com histórico, "
         "registros e unidades afetadas", "Ofício"]],
       "Elaborado pelo autor com base em documentos da distribuidora estudada. "
       "* O ofício de representação tem numeração imediatamente anterior à do ofício "
       "enviado ao município em 26/08/2025.",
       widths=[3.4, 8.6, 4.0])
body(doc, "Entre o primeiro e o último desligamento passaram-se **40 dias**. A regulação "
     "do compartilhamento determina que situações que ofereçam risco sejam corrigidas de "
     "imediato (ANEEL; ANATEL, 2014), e o contrato-modelo de compartilhamento da "
     "distribuidora fixa o prazo de 24 horas após a notificação quando a ocupação "
     "apresenta risco ao sistema elétrico. Nenhum dos dois prazos foi cumprido. Como a "
     "travessia foi feita em estrutura própria da operadora, e não nos postes da "
     "distribuidora, a cláusula contratual não se aplicava diretamente, o que levou o caso "
     "às vias administrativa municipal e judicial. O risco só cessou quando a própria "
     "distribuidora cortou o cabo, após o quinto desligamento. A operadora A regularizou "
     "depois a travessia; na prática da distribuidora, porém, a regularização nem sempre "
     "ocorre, o que o levantamento de campo (seção 4.2) permite examinar no restante da "
     "rede.")

# -------------------------------------------------------------------------
h3(doc, "4.1.3 Registros da proteção")
body(doc, "A Tabela 1 reúne os cinco desligamentos registrados pelo sistema de supervisão "
     "no religador do alimentador. Em todos, atuou a proteção de sobrecorrente de neutro "
     "(função 50/51N), e o religador fechou automaticamente cerca de 2 segundos depois. "
     "Cada evento interrompeu 24 unidades consumidoras, entre elas a unidade industrial, "
     "instalações do serviço municipal de água e esgoto e prédios públicos — o impacto do "
     "cruzamento irregular vai além da segurança, alcançando serviços essenciais.")
tabela(doc, "Tabela", "Desligamentos do religador do alimentador associados ao cruzamento "
       "irregular (2025)",
       ["Data e hora", "Duração (s)", "Fase A (A)", "Fase B (A)", "Fase C (A)",
        "Neutro (A)", "Fase C antes da falta (A)"],
       [["21/08 17:38", "2,07", "175", "189", "350", "189", "170"],
        ["05/09 17:49", "2,07", "177", "189", "311", "150", "176"],
        ["29/09 15:31", "2,07", "201", "211", "337", "151", "198"],
        ["30/09 14:44", "2,06", "205", "218", "385", "199", "202"],
        ["30/09 17:47", "2,07", "209", "224", "377", "186", "188"]],
       "Elaborado pelo autor com base nos relatórios do sistema de supervisão da "
       "distribuidora estudada.", widths=[2.6, 2.0, 1.9, 1.9, 1.9, 1.9, 3.0])
body(doc, "Três padrões se repetem e indicam uma causa única e persistente:")
alineas(doc, [
    "**a falta envolve sempre a fase C**, com corrente de 311 a 385 A, enquanto as fases "
    "A e B permanecem próximas da corrente de carga; é o comportamento esperado de um "
    "contato entre um único condutor e um elemento aterrado — no caso, a cordoalha de aço "
    "do cabo de telecomunicações, presa a postes fincados no solo",
    "**a corrente de neutro de 150 a 199 A** confirma que a corrente de falta retorna pela "
    "terra; ela é pouco maior que a corrente de carga (a corrente da fase C sobe apenas 1,7 "
    "a 2,1 vezes em relação ao valor anterior à falta), o que caracteriza uma falta de "
    "impedância relativamente alta, típica de contato por meio de estruturas e solo, e não "
    "de um curto-circuito franco",
    "**todos os eventos ocorreram à tarde (14h44 a 17h49), entre agosto e setembro**, "
    "período seco e quente; a hipótese mais provável é que a dilatação térmica dos "
    "condutores, somada ao vento, aumente a flecha no vão e reduza a distância até o "
    "contato — por isso os projetos de compartilhamento aprovados pela distribuidora "
    "verificam as distâncias na condição mais desfavorável, de flecha máxima a 50 °C"])
foto("Cabo óptico e cordoalha de aço recolhidos no local após o 5º desligamento",
     "fig_cordoalha_recolhida.jpg", 7.5, "Acervo da distribuidora estudada (30/09/2025).")
body(doc, "O religamento automático é um recurso de continuidade do fornecimento, "
     "projetado para faltas transitórias, como galhos e descargas atmosféricas. Diante de "
     "um contato persistente, porém, ele **reenergiza o circuito com a cordoalha ainda "
     "encostada ou muito próxima da fase**. A cada religamento, a cordoalha, a ancoragem e "
     "os postes da operadora A podem voltar a ficar energizados, agora sem nenhum aviso "
     "para quem está na via.")

# -------------------------------------------------------------------------
h3(doc, "4.1.4 Não conformidades")
body(doc, "O Quadro 2 compara a instalação com os requisitos aplicáveis. A distância "
     "mínima de 1,50 m entre o cabo de telecomunicações e a rede de 11,9 kV, exigida "
     "pela norma de compartilhamento (ABNT, 2005) e adotada nos projetos de ocupantes "
     "aprovados pela distribuidora, foi reduzida a zero nos momentos de contato.")
tabela(doc, "Quadro", "Requisitos aplicáveis e situação encontrada",
       ["Requisito", "Fonte", "Situação encontrada"],
       [["Instalação junto à rede somente com projeto aprovado e anuência da distribuidora",
         "Res. Conjunta ANEEL/Anatel nº 4/2014; REN ANEEL nº 1.044/2022; contrato",
         "Travessia em estrutura própria, fora do contrato, sem projeto e sem comunicação"],
        ["Distância mínima de 1,50 m entre o cabo de telecomunicações e a rede de 1 a 15 kV, "
         "na flecha máxima", "ABNT NBR 15214", "Contato com a fase C (distância nula) em "
         "5 ocasiões"],
        ["Pessoa não autorizada fora da zona controlada (raio de 1,38 m na faixa de 10 a "
         "15 kV, que inclui 11,9 kV)",
         "NR-10, item 10.8 e Anexo II", "Cabo instalado a ponto de tocar a fase, isto é, "
         "dentro da zona de risco (0,38 m), por equipe não autorizada pela distribuidora"],
        ["Correção imediata de situação de risco; 24 h após notificação",
         "Res. Conjunta nº 4/2014; contrato-modelo da distribuidora",
         "Risco mantido por pelo menos 40 dias"],
        ["Autorização do município para uso do espaço público", "Legislação municipal",
         "Travessia sobre via pública sem autorização"],
        ["Identificação do ocupante", "Res. Conjunta nº 4/2014; ABNT NBR 15214",
         "Atendido: cabo identificado com o nome da operadora A"]],
       "Elaborado pelo autor.", widths=[6.0, 4.6, 5.4])
body(doc, "O único requisito atendido foi a identificação: o cabo trazia o nome da "
     "operadora A. O fato mostra que a identificação, embora necessária para "
     "responsabilizar o ocupante, não garante uma instalação segura — o que torna "
     "insuficiente uma fiscalização limitada a contar plaquetas.")

# -------------------------------------------------------------------------
h3(doc, "4.1.5 Exposição ao risco")
body(doc, "O caso afeta os três grupos considerados neste trabalho.")
body(doc, "**População.** Uma estimativa de ordem de grandeza mostra a gravidade da "
     "energização da cordoalha. Se a corrente de neutro registrada (I_N) escoasse para a "
     "terra pela base de um poste da operadora A, com resistência de aterramento R_T, a "
     "elevação de potencial da estrutura seria:")
equacao(doc, "V = I_N × R_T", 1)
body(doc, "Com I_N entre 150 e 199 A e uma resistência de apenas 10 Ω — valor baixo para "
     "um poste sem aterramento dedicado —, V resultaria entre 1,5 e 2,0 kV. Trata-se de "
     "um limite superior ilustrativo, pois parte da corrente retorna por outros caminhos, "
     "mas o resultado fica muito acima das tensões de toque toleráveis pelo corpo humano, "
     "da ordem de algumas centenas de volts para tempos de exposição de fração de segundo "
     "(IEEE, 2013). Um pedestre encostado no poste da operadora, à espera do ônibus, ou um "
     "motorista que pare para afastar um cabo caído estaria exposto ao choque. Esse "
     "mecanismo corresponde à causa \"cabo energizado no solo ou falha de equipamento\", "
     "que respondeu por 79 acidentes e 39 mortes de terceiros no Brasil em 2025 (ANEEL, "
     "2026). Há ainda o risco mecânico: um cabo rompido ou baixo sobre uma via com "
     "tráfego de caminhões pode ser enganchado e arrastado, derrubando postes.")
body(doc, "**Eletricista da distribuidora.** A equipe que atende a ocorrência encontra "
     "uma situação anormal: um condutor estranho à rede, em contato intermitente com a "
     "fase, e um religador que reenergiza o circuito automaticamente. Foi essa equipe que, "
     "em 30/09/2025, cortou e recolheu o cabo da operadora A. A NR-10 exige que o "
     "trabalho seja feito com o circuito desenergizado ou, se energizado, com "
     "procedimento específico, e que se impeça a reenergização (BRASIL, 2004). O "
     "procedimento da distribuidora prevê o bloqueio do religamento automático antes da "
     "intervenção, o que reduz a probabilidade do acidente, mas não elimina o perigo: o "
     "condutor de terceiro continua presente e fora do controle da distribuidora.")
body(doc, "**Instalador de telecomunicações.** A equipe da operadora A lançou um cabo "
     "metálico sob uma rede de 11,9 kV, dentro da zona de risco, sem projeto e sem "
     "articulação com a distribuidora. A nova NR-10, com vigência a partir de junho de "
     "2027, passa a exigir que o trabalho em proximidade no compartilhamento de "
     "infraestrutura seja feito apenas por trabalhadores autorizados, com análise de "
     "risco (BRASIL, 2026). O caso mostra por que a exigência é necessária: o risco para o "
     "instalador é o mesmo do eletricista, sem o mesmo preparo.")

body(doc, "O Quadro 3 classifica o risco do caso com a matriz 5×5 do Programa de "
     "Gerenciamento de Riscos da própria distribuidora (metodologia AIHA recomendada "
     "pela Fundacentro). A severidade 4 corresponde a \"lesão ou doença incapacitante ou "
     "mortal\"; a probabilidade segue a escala do programa baseada nos controles "
     "existentes.")
tabela(doc, "Quadro", "Classificação do risco do caso pela matriz do PGR da distribuidora",
       ["Grupo exposto", "Perigo", "Severidade", "Probabilidade (controle existente)",
        "Nível de risco"],
       [["População na via", "Choque por contato com estrutura energizada; queda de cabo",
         "4 — mortal", "4 — controle deficiente (só a proteção da rede)", "Substancial"],
        ["Eletricista da distribuidora", "Choque durante o atendimento; religamento "
         "automático", "4 — mortal", "2 — controle em conformidade legal (procedimento com "
         "bloqueio do religamento)", "Moderado"],
        ["Instalador de telecomunicações", "Choque por aproximação da MT", "4 — mortal",
         "5 — controle inexistente", "Intolerável"]],
       "Elaborado pelo autor com a matriz de risco do PGR da distribuidora estudada.",
       widths=[3.2, 4.0, 2.2, 4.2, 2.4])
body(doc, "O contraste com o inventário de riscos vigente é relevante. No PGR da "
     "distribuidora, o choque elétrico aparece em 16 cargos, sempre com probabilidade 1 e "
     "severidade 1 (\"Trivial — nenhuma ação necessária\"), embora os danos descritos "
     "incluam parada cardiorrespiratória e morte. Pela escala de severidade do próprio "
     "programa, um dano mortal é de nível 4, o que levaria o risco no mínimo ao nível "
     "Moderado. O inventário também não identifica o perigo do trabalho em postes "
     "compartilhados nem a presença de condutores de terceiros. A NR-1 exige que a "
     "avaliação considere a severidade das possíveis lesões e seja revista após a "
     "ocorrência de eventos perigosos (BRASIL, 2020); o caso é, portanto, motivo para a "
     "revisão do inventário.")

# -------------------------------------------------------------------------
h3(doc, "4.1.6 Medidas de prevenção")
body(doc, "Seguindo a hierarquia de medidas de prevenção da NR-1, o caso indica:")
alineas(doc, [
    "**eliminação**: retirada do cruzamento irregular; nova travessia somente por "
    "projeto aprovado, com a distância de norma na flecha máxima ou por travessia "
    "subterrânea",
    "**proteção coletiva e engenharia**: uso de cordoalha dielétrica nas travessias sob "
    "a rede, solução já prevista nos projetos de outros ocupantes aprovados pela "
    "distribuidora; aterramento e seccionamento de cordoalhas metálicas próximas da rede",
    "**medidas administrativas**: manter o bloqueio do religamento automático previsto "
    "no procedimento e estendê-lo a qualquer suspeita de contato persistente; análise da "
    "sequência de desligamentos pelo sistema de supervisão para identificar faltas "
    "repetitivas na mesma fase; inspeção periódica das "
    "travessias; canal de comunicação com o município para obras na faixa pública; "
    "inclusão, no PGR, do perigo de trabalho em poste compartilhado e reclassificação do "
    "choque elétrico e da queda de altura",
    "**equipamento de proteção individual**: mantido como última barreira, conforme "
    "a NR-6 e a NR-10"])

h3(doc, "4.1.7 Síntese do caso")
body(doc, "O caso demonstra, com registros objetivos da proteção da rede, que uma "
     "ocupação irregular por cabo de telecomunicações não é apenas um problema de "
     "ordenamento urbano ou de receita da distribuidora: ela criou, durante 40 dias, uma "
     "condição de choque elétrico para a população e para os trabalhadores das duas "
     "empresas, em uma via de tráfego intenso, e interrompeu cinco vezes o fornecimento "
     "a serviços essenciais. Também evidencia três lacunas: a falta de instrumento para "
     "exigir a correção imediata de instalações feitas fora do contrato; a dependência "
     "do religamento automático, inadequado para contatos persistentes; e um inventário "
     "de riscos que não reconhece o perigo. A identificação do cabo e a existência de "
     "contrato não impediram a irregularidade. O levantamento "
     "de campo (seção 4.2) verifica se as condições que permitiram esse caso estão "
     "presentes no restante da rede.")

# =========================================================================
doc.add_page_break()
h1_center(doc, "Referências desta seção (incorporar à lista geral)")
for r in [
    "AGÊNCIA NACIONAL DE ENERGIA ELÉTRICA (Brasil). **Segurança do trabalho e das "
    "instalações**. Brasília, DF: ANEEL, 2026. Conjunto de dados. Disponível em: "
    "https://dadosabertos.aneel.gov.br/dataset/seguranca-do-trabalho-e-das-instalacoes. "
    "Acesso em: 29 dez. 2026.",
    "AGÊNCIA NACIONAL DE ENERGIA ELÉTRICA (Brasil); AGÊNCIA NACIONAL DE "
    "TELECOMUNICAÇÕES (Brasil). **Resolução Conjunta nº 4, de 16 de dezembro de "
    "2014**. Aprova o preço de referência para o compartilhamento de postes entre "
    "distribuidoras de energia elétrica e prestadoras de serviços de telecomunicações e "
    "estabelece regras para uso e ocupação dos pontos de fixação. Brasília, DF, 2014.",
    "AGÊNCIA NACIONAL DE ENERGIA ELÉTRICA (Brasil). **Resolução Normativa nº 1.044, de "
    "27 de setembro de 2022**. Estabelece os procedimentos para o compartilhamento de "
    "infraestrutura das distribuidoras. Brasília, DF, 2022. [PREENCHER: conferir ementa]",
    "ASSOCIAÇÃO BRASILEIRA DE NORMAS TÉCNICAS. **NBR 15214**: rede de distribuição de "
    "energia elétrica: compartilhamento de infraestrutura com redes de "
    "telecomunicações. Rio de Janeiro: ABNT, 2005. [PREENCHER: atualizar se for usada a "
    "edição 2024]",
    "BRASIL. Ministério do Trabalho e Emprego. **NR-10**: segurança em instalações e "
    "serviços em eletricidade. Brasília, DF, 2004.",
    "BRASIL. Ministério do Trabalho e Emprego. **Portaria MTE nº 737, de 2026**. Aprova a "
    "nova redação da Norma Regulamentadora nº 10. Brasília, DF, 2026. [PREENCHER: data "
    "completa]",
    "BRASIL. Ministério do Trabalho e Emprego. **NR-1**: disposições gerais e "
    "gerenciamento de riscos ocupacionais. Brasília, DF, 2020. [PREENCHER: citar a "
    "redação vigente]",
    "INSTITUTE OF ELECTRICAL AND ELECTRONICS ENGINEERS. **IEEE Std 80-2013**: IEEE guide "
    "for safety in AC substation grounding. New York: IEEE, 2013.",
]:
    ref(doc, r)


def fixar_larguras(document):
    """Layout fixo + gridCol, para Word e LibreOffice respeitarem as larguras."""
    from tcc_estilo import OxmlElement, qn
    for t in document.tables:
        tblPr = t._tbl.tblPr
        lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
        larg = [c.width for c in t.rows[0].cells]
        grid = t._tbl.tblGrid
        for gc, w in zip(grid.findall(qn("w:gridCol")), larg):
            if w:
                gc.set(qn("w:w"), str(int(w / 635)))


fixar_larguras(doc)
doc.save(OUT)
print("OK:", OUT)
