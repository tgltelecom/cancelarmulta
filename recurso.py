"""
recurso.py — Gerador automático de recurso administrativo de multa
CancelarMulta.com.br
"""

import io
from datetime import date
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH


# ─────────────────────────────────────────────
# Base de argumentos por tipo de infração
# ─────────────────────────────────────────────
INFRACOES = {
    "velocidade_20_50": {
        "descricao": "Excesso de velocidade (20% a 50% acima do limite) — art. 218, II, do CTB",
        "codigo": "74550",
        "argumentos": [
            (
                "Da Nulidade por Ausência ou Irregularidade do Certificado de Aferição do Equipamento",
                """A autuação por excesso de velocidade mediante equipamento eletrônico exige, para sua validade, que o instrumento de medição esteja devidamente aferido e com certificado vigente, expedido pelo INMETRO, conforme determinam o art. 280, § 4º do CTB e a Resolução CONTRAN nº 396/2011.

O prazo máximo de validade da aferição de radares fixos é de 12 (doze) meses. A ausência de informação sobre o número e a validade do certificado de aferição no auto de infração constitui nulidade formal insanável, por impossibilitar a ampla defesa do autuado, que fica impedido de verificar a regularidade do instrumento de medição utilizado na autuação.

Reiterada jurisprudência do SENATRAN reconhece que a ausência de comprovação da aferição válida do equipamento é causa de cancelamento do auto de infração, por violação ao princípio da legalidade e ao devido processo legal administrativo.""",
            ),
            (
                "Da Ausência ou Inadequação da Sinalização no Local da Autuação",
                """O recorrente afirma que, no trecho indicado no auto de infração, não havia sinalização vertical clara, visível e prévia indicando o limite de velocidade aplicável ao local. A ausência ou inadequação de sinalização configura irregularidade que contamina a validade da autuação, nos termos da Resolução CONTRAN nº 396/2011, art. 6º, e do art. 87 do CTB.

Cabe ao órgão de trânsito garantir que a via esteja devidamente sinalizada antes de se proceder à fiscalização eletrônica. Sem sinalização prévia, é inviável exigir do condutor o cumprimento de limite que não lhe foi comunicado de forma clara e inequívoca.""",
            ),
            (
                "Da Margem de Erro do Equipamento e da Velocidade Considerada",
                """A Resolução CONTRAN nº 396/2011 determina que os equipamentos de medição de velocidade devem descontar a margem de erro máxima admitida pelo INMETRO antes de lavrar o auto de infração. Caso tal desconto não tenha sido aplicado sobre a velocidade registrada, a velocidade considerada para efeitos da autuação está equivocada, o que invalida o enquadramento.""",
            ),
        ],
    },

    "velocidade_ate_20": {
        "descricao": "Excesso de velocidade (até 20% acima do limite) — art. 218, I, do CTB",
        "codigo": "74630",
        "argumentos": [
            (
                "Da Nulidade por Irregularidade do Certificado de Aferição",
                """A autuação por excesso de velocidade exige equipamento com certificado de aferição válido, conforme Resolução CONTRAN nº 396/2011. A ausência deste dado no auto invalida a autuação por cerceamento ao direito de defesa.""",
            ),
            (
                "Da Margem de Erro e da Velocidade Regularizada",
                """A velocidade registrada deve ser reduzida da margem de erro admitida pelo INMETRO (em geral 3 km/h para equipamentos fixos). Caso aplicada a margem de erro, a velocidade real pode estar dentro do limite legal, tornando a infração inexistente.""",
            ),
            (
                "Da Sinalização Insuficiente no Local",
                """Nos termos do art. 87 do CTB, a via deve estar devidamente sinalizada antes da fiscalização. A ausência de placa indicando o limite de velocidade de forma clara e visível antes do ponto de medição invalida a autuação.""",
            ),
        ],
    },

    "velocidade_acima_50": {
        "descricao": "Excesso de velocidade (acima de 50% do limite) — art. 218, III, do CTB",
        "codigo": "74720",
        "argumentos": [
            (
                "Da Nulidade por Ausência de Certificado de Aferição Vigente",
                """Para infrações por excesso de velocidade de maior gravidade, a exigência de comprovação da regularidade do equipamento é ainda mais rigorosa. O auto de infração deve conter, ou ter disponível para consulta, o número e a validade do certificado de aferição emitido pelo INMETRO, sob pena de nulidade absoluta por violação ao art. 280, § 4º do CTB.""",
            ),
            (
                "Da Imperiosidade da Identificação Clara das Condições de Tráfego",
                """Velocidades registradas acima de 50% do limite suscitam questionamentos sobre as condições do local: fluxo, sinalização, obras, desvios. O auto deve descrever as condições de tráfego e a inexistência de fatores externos que possam ter influenciado a medição.""",
            ),
            (
                "Do Direito à Produção de Provas",
                """O recorrente reserva-se o direito de solicitar cópia da imagem capturada pelo equipamento, bem como do relatório de funcionamento do mesmo na data da autuação, para análise da autenticidade e regularidade da medição.""",
            ),
        ],
    },

    "celular": {
        "descricao": "Uso de aparelho de comunicação ao volante — art. 252, VIII, do CTB",
        "codigo": "55411",
        "argumentos": [
            (
                "Da Insuficiência da Prova Fotográfica para Identificação do Uso do Aparelho",
                """A infração prevista no art. 252, VIII, do CTB exige prova robusta de que o condutor estava efetivamente utilizando aparelho de comunicação enquanto dirigia. A simples imagem do interior do veículo, sem que seja possível identificar com clareza o aparelho sendo segurado ou operado, é insuficiente para embasar a autuação.

O STJ e o SENATRAN possuem entendimento pacificado no sentido de que a foto deve mostrar, com nitidez, o aparelho sendo segurado pelo motorista em movimento. Imagens com baixa resolução, ângulo inadequado ou que mostram apenas o motorista sem identificar o aparelho não constituem prova hábil para lavratura do auto.""",
            ),
            (
                "Da Possibilidade de Confusão com Outros Objetos",
                """Frequentemente, autuações por suposto uso de celular ocorrem quando o condutor segura outros objetos (copo, documento, objeto pessoal) que podem ser confundidos com aparelho de comunicação a partir da imagem captada. Sem prova inequívoca do uso de aparelho de comunicação, a autuação carece de justa causa.""",
            ),
            (
                "Do Princípio do In Dubio Pro Reo no Processo Administrativo",
                """Na dúvida sobre os fatos, o princípio do in dubio pro reo, aplicável ao processo administrativo sancionatório por analogia ao princípio constitucional da presunção de inocência (art. 5º, LVII, da CF), impõe a absolvição do autuado. A prova da infração é ônus do órgão autuador, e não do condutor.""",
            ),
        ],
    },

    "sinal": {
        "descricao": "Avanço de sinal vermelho — art. 208 do CTB",
        "codigo": "60501",
        "argumentos": [
            (
                "Da Irregularidade do Equipamento de Fiscalização e Ausência de Aferição",
                """Equipamentos de monitoramento de semáforos são sujeitos às mesmas exigências de aferição periódica que radares de velocidade, nos termos da Resolução CONTRAN nº 254/2007. O auto de infração deve identificar o equipamento e comprovar sua regularidade perante o INMETRO.""",
            ),
            (
                "Da Insuficiência das Imagens para Caracterizar a Infração",
                """O avanço de sinal vermelho exige imagens sequenciais que demonstrem o sinal fechado e a passagem do veículo pela faixa de retenção após o acendimento da luz vermelha. Imagens únicas ou com resolução insuficiente para identificar o semáforo e o veículo em movimento não comprovam a infração.""",
            ),
            (
                "Da Possibilidade de Circunstância Excludente",
                """O condutor pode ter avançado o sinal em situação de emergência ou para evitar colisão iminente, hipóteses que afastam a culpabilidade nos termos do art. 188 do Código Civil aplicado ao direito administrativo. Ausente investigação sobre as circunstâncias, a autuação é precipitada.""",
            ),
        ],
    },

    "estacionamento": {
        "descricao": "Estacionamento em local proibido — art. 181 do CTB",
        "codigo": "55250",
        "argumentos": [
            (
                "Da Ausência ou Insuficiência de Sinalização Proibitiva no Local",
                """A proibição de estacionamento deve ser indicada por sinalização vertical (placa R-6a ou similar) ou horizontal (pintura de meio-fio) visível e em conformidade com o Manual Brasileiro de Sinalização de Trânsito. Sem sinalização adequada, o condutor não tem como saber da restrição, tornando a autuação indevida.""",
            ),
            (
                "Da Irregularidade Formal do Auto de Infração",
                """O auto de infração deve descrever com precisão o local, o fundamento legal e o motivo da proibição. A descrição genérica ou incorreta do local da infração constitui vício formal que compromete a validade do ato administrativo, nos termos do art. 281 do CTB.""",
            ),
            (
                "Da Ausência de Identificação do Agente Autuador",
                """O auto de infração deve identificar o agente de trânsito responsável pela autuação, com nome e matrícula legíveis, conforme exige o art. 280, § 3º do CTB. A ausência ou ilegibilidade desta identificação constitui causa de nulidade.""",
            ),
        ],
    },

    "cnh_vencida": {
        "descricao": "Dirigir com CNH vencida — art. 162, I, do CTB",
        "codigo": "51851",
        "argumentos": [
            (
                "Da Regularização Posterior da CNH",
                """Caso o recorrente tenha renovado sua CNH após a data da autuação, tal fato demonstra que a irregularidade era sanável e já foi sanada. A jurisprudência do SENATRAN admite a atenuação ou cancelamento em casos onde houve esforço do condutor para regularizar sua situação.""",
            ),
            (
                "Da Divergência entre a Data de Vencimento e a Data da Autuação",
                """O recorrente questiona a data de vencimento considerada no auto de infração, requerendo seja verificada a data exata de expiração constante no documento, para confirmação de que a CNH estava, de fato, vencida no momento da autuação.""",
            ),
            (
                "Da Proporcionalidade da Sanção",
                """O princípio da proporcionalidade, consagrado na Lei nº 9.784/99, deve orientar a aplicação de sanções administrativas. No caso em tela, considerando os antecedentes do recorrente e a ausência de dano efetivo ao trânsito, requer-se a reavaliação da penalidade aplicada.""",
            ),
        ],
    },

    "ultrapassagem": {
        "descricao": "Ultrapassagem em local proibido — art. 214 do CTB",
        "codigo": "60402",
        "argumentos": [
            (
                "Da Ausência de Sinalização Proibitiva Visível",
                """A proibição de ultrapassagem deve ser sinalizada por marca viária (faixa contínua) e/ou placa vertical, ambas visíveis e em conformidade com o MBST. A ausência de sinalização adequada compromete a validade da autuação.""",
            ),
            (
                "Da Insuficiência das Provas para Caracterizar a Ultrapassagem",
                """O auto de infração deve descrever com precisão as circunstâncias da suposta ultrapassagem. Imagens ou relatos genéricos, sem identificar claramente o veículo do recorrente e o local exato, não constituem prova suficiente.""",
            ),
            (
                "Das Condições da Via no Momento da Infração",
                """A configuração da via, visibilidade, presença de obras ou desvios podem ter contribuído para a manobra realizada. Tais circunstâncias devem ser consideradas na análise da culpabilidade do condutor.""",
            ),
        ],
    },

    "bafometro": {
        "descricao": "Conduzir veículo sob influência de álcool — art. 165 e 276 do CTB",
        "codigo": "51571",
        "argumentos": [
            (
                "Da Nulidade por Irregularidade do Etilômetro Utilizado na Autuação",
                """O etilômetro (bafômetro) é um instrumento de medição sujeito à regulamentação metrológica do INMETRO, conforme a Portaria INMETRO nº 006/2002 e a Resolução CONTRAN n² 432/2013. Para que a medição produzida por tal equipamento tenha validade jurídica, o instrumento deve possuir certificado de verificação periódica dentro do prazo de validade, emitido por organismo de inspeção credenciado pelo INMETRO.

A ausência de comprovação da regularidade metrológica do etilômetro utilizado na autuação constitui nulidade formal insanável do auto de infração, por impossibilitar ao autuado verificar a confiabilidade do instrumento de medição, violando o princípio da ampla defesa (art. 5º, LV, da CF).

O SENATRAN firmou entendimento em diversas decisões que a ausência do número e data de validade da calibração do etilômetro no auto de infração ou no boletim de ocorrência é causa de cancelamento da penalidade.""",
            ),
            (
                "Da Ausência do Segundo Teste Confirmatório Exigido por Lei",
                """A Resolução CONTRAN n² 432/2013 e o art. 277, § 2º do CTB estabelecem que, constatada a possibilidade de infração por embriaguez, o agente de trânsito deve submeter o condutor a dois testes com intervalo mínimo de 5 minutos entre eles, utilizando o mesmo equipamento.

A ausência de realização do segundo teste confirmatório, ou a não observância do intervalo mínimo exigido, constitui vício procedimental que invalida a autuação, uma vez que o procedimento bifásico é requisito legal para a caracterização da infração, e não mera formalidade dispensável.

Neste sentido, o STJ consolidou o entendimento de que o procedimento estabelecido em lei deve ser observado rigorosamente, sob pena de nulidade da autuação (REsp 1.361.939/SP)..""",
            ),
            (
                "Das Irregularidades Formais no Procedimento de Autuação",
                """O art. 277 do CTB e a Resolução CONTRAN nº 432/2013 estabelecem um procedimento específico e detalhado para a autuação por embriaguez ao volante, incluindo: a identificação do condutor, a descrição das circunstâncias da abordagem, o registro dos sinais clínicos observados, o resultado dos testes realizados, a identificação e o número de registro do etilômetro e a assinatura de testemunhas quando o condutor se recusar a assinar.

Qualquer inobservância deste rito formal — como a ausência de testemunhas no caso de recusa à assinatura, a não descrição dos sinais clínicos, ou a ausência de identificação correta do equipamento — invalida o auto de infração, por violação ao devido processo legal administrativo.""",
            ),
            (
                "Da Ausência de Prova Suficiente da Concentração Alcoólica Acima do Limite Legal",
                """O art. 276 do CTB fixou em 0,05 g/L de sangue (equivalente a 0,3 mg/L de ar alveolar) o limite de tolerância para concentração de álcool. Abaixo deste limite, não há infração de trânsito caracterizada.

O recorrente questiona a confiabilidade da medição apresentada, considerando: (i) a possibilidade de interferentes na medição (substâncias como antispépticos bucais, determinados medicamentos e alimentos fermentados podem gerar leituras falsas positivas em alguns etilômetros); (ii) a ausência de comprovação de que o condutor esperou o tempo mínimo de 20 minutos sem ingerir nenhuma substância antes do teste, conforme recomendado pelos protocolos técnicos; e (iii) a margem de erro do equipamento, que deve ser descontada do resultado bruto.""",
            ),
        ],
    },

    "outro": {
        "descricao": "Infração de trânsito",
        "codigo": "—",
        "argumentos": [
            (
                "Da Nulidade Formal do Auto de Infração",
                """O auto de infração deve preencher todos os requisitos do art. 280 do CTB, incluindo: identificação do infrator ou do veículo, a infração cometida, local, data e hora, o enquadramento legal e a identificação do agente autuador. A ausência de qualquer desses elementos acarreta a nulidade do ato administrativo.""",
            ),
            (
                "Do Direito à Ampla Defesa e ao Contraditório",
                """O art. 5º, LV, da Constituição Federal garante aos litigantes em processo administrativo o contraditório e a ampla defesa, com os meios e recursos a ela inerentes. O recorrente exercita esse direito fundamental ao impugnar a presente autuação, requerendo análise criteriosa de todos os aspectos do auto de infração.""",
            ),
            (
                "Do Princípio da Legalidade",
                """Toda autuação de trânsito deve estar estritamente fundamentada em lei e em regulamentação do CONTRAN. A ausência de fundamentação legal clara ou o enquadramento equivocado da conduta configura ilegalidade que deve ser corrigida pela JARI.""",
            ),
        ],
    },
}

MESES_PT = [
    "", "janeiro", "fevereiro", "março", "abril", "maio", "junho",
    "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"
]

ESTADOS = {
    "AC": "Acre", "AL": "Alagoas", "AM": "Amazonas", "BA": "Bahia",
    "CE": "Ceará", "DF": "Distrito Federal", "ES": "Espírito Santo",
    "GO": "Goiás", "MA": "Maranhão", "MG": "Minas Gerais",
    "MS": "Mato Grosso do Sul", "MT": "Mato Grosso", "PA": "Pará",
    "PB": "Paraíba", "PE": "Pernambuco", "PI": "Piauí", "PR": "Paraná",
    "RJ": "Rio de Janeiro", "RN": "Rio Grande do Norte", "RO": "Rondônia",
    "RR": "Roraima", "RS": "Rio Grande do Sul", "SC": "Santa Catarina",
    "SE": "Sergipe", "SP": "São Paulo", "TO": "Tocantins",
}


def _add_para(doc, text, bold=False, italic=False, size=12,
              align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=6):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    return p


def _add_heading(doc, text, size=13, align=WD_ALIGN_PARAGRAPH.CENTER):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    run.bold = True
    run.font.size = Pt(size)
    return p


def gerar_recurso(dados: dict) -> bytes:
    """
    Gera o recurso Word e retorna o conteúdo como bytes.

    dados = {
        "nome": str,
        "cpf": str (opcional),
        "email": str,
        "auto": str,       # número do auto de infração
        "placa": str,
        "data_infracao": str,  # YYYY-MM-DD
        "estado": str,         # sigla, ex: SP
        "infracao": str,       # chave do dict INFRACOES
    }
    """
    tipo = dados.get("infracao", "outro")
    info = INFRACOES.get(tipo, INFRACOES["outro"])

    nome = dados.get("nome", "REQUERENTE")
    auto = dados.get("auto", "—")
    placa = dados.get("placa", "—")
    estado_sigla = dados.get("estado", "")
    estado_nome = ESTADOS.get(estado_sigla, estado_sigla)
    cpf = dados.get("cpf", "—")

    try:
        d = date.fromisoformat(dados.get("data_infracao", ""))
        data_formatada = f"{d.day} de {MESES_PT[d.month]} de {d.year}"
    except Exception:
        data_formatada = dados.get("data_infracao", "—")

    hoje = date.today()
    data_hoje = f"{hoje.day} de {MESES_PT[hoje.month]} de {hoje.year}"

    doc = Document()

    # Margens
    for section in doc.sections:
        section.top_margin = Cm(3)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(3)
        section.right_margin = Cm(2)

    # Cabeçalho
    _add_heading(doc, "RECURSO ADMINISTRATIVO DE INFRAÇÃO DE TRÂNSITO", size=13)
    _add_heading(doc, "PRIMEIRA INSTÂNCIA — JUNTA ADMINISTRATIVA DE RECURSOS DE INFRAÇÕES (JARI)", size=11)
    doc.add_paragraph()

    _add_para(doc, f"DETRAN/{estado_sigla} — Departamento Estadual de Trânsito de {estado_nome}",
              bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, size=11)
    doc.add_paragraph()

    # Partes
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(6)
    r1 = p.add_run("RECORRENTE: ")
    r1.bold = True
    r1.font.size = Pt(12)
    r2 = p.add_run(f"{nome.upper()}, portador do CPF nº {cpf}, proprietário/condutor do veículo de placa {placa.upper()}.")
    r2.font.size = Pt(12)

    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p2.paragraph_format.space_after = Pt(6)
    r1 = p2.add_run("AUTO DE INFRAÇÃO Nº: ")
    r1.bold = True
    r1.font.size = Pt(12)
    r2 = p2.add_run(f"{auto} | Placa: {placa.upper()} | Data da Infração: {data_formatada}")
    r2.font.size = Pt(12)

    p3 = doc.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p3.paragraph_format.space_after = Pt(12)
    r1 = p3.add_run("INFRAÇÃO: ")
    r1.bold = True
    r1.font.size = Pt(12)
    r2 = p3.add_run(info["descricao"])
    r2.font.size = Pt(12)

    doc.add_paragraph()
    _add_heading(doc, "RECURSO ADMINISTRATIVO", size=12)
    doc.add_paragraph()

    # Introdução
    _add_para(doc, (
        f"O recorrente, devidamente qualificado acima, vem, respeitosamente, à presença de Vossa Excelência, "
        f"com fulcro no art. 285 do Código de Trânsito Brasileiro (Lei nº 9.503/97) e na Resolução CONTRAN nº 619/2016, "
        f"interpor o presente RECURSO ADMINISTRATIVO em face do Auto de Infração nº {auto}, "
        f"pelos fatos e fundamentos a seguir expostos."
    ), size=12)

    doc.add_paragraph()

    # Fatos
    _add_heading(doc, "I — DOS FATOS", size=12, align=WD_ALIGN_PARAGRAPH.LEFT)
    _add_para(doc, (
        f"O recorrente foi autuado em {data_formatada}, através do auto de infração nº {auto}, "
        f"em decorrência de suposta prática da infração de código {info['codigo']} — {info['descricao']}. "
        f"O recorrente, no entanto, impugna a referida autuação, pelos fundamentos jurídicos a seguir expostos, "
        f"requerendo seu cancelamento."
    ), size=12)

    doc.add_paragraph()

    # Argumentos jurídicos
    _add_heading(doc, "II — DO DIREITO", size=12, align=WD_ALIGN_PARAGRAPH.LEFT)

    for i, (titulo, texto) in enumerate(info["argumentos"], start=1):
        _add_heading(doc, f"2.{i} — {titulo}", size=12, align=WD_ALIGN_PARAGRAPH.LEFT)
        _add_para(doc, texto, size=12)
        doc.add_paragraph()

    # Dispositivo constitucional
    _add_heading(doc, f"2.{len(info['argumentos'])+1} — Do Princípio da Ampla Defesa e do Contraditório",
                 size=12, align=WD_ALIGN_PARAGRAPH.LEFT)
    _add_para(doc, (
        "O art. 5º, LV, da Constituição Federal garante aos litigantes em processo administrativo o contraditório "
        "e a ampla defesa, com os meios e recursos a ela inerentes. A presente impugnação constitui exercício "
        "legítimo desse direito fundamental, devendo ser conhecida e apreciada em toda a sua extensão pela JARI."
    ), size=12)

    doc.add_paragraph()

    # Pedido
    _add_heading(doc, "III — DO PEDIDO", size=12, align=WD_ALIGN_PARAGRAPH.LEFT)
    _add_para(doc, "Diante do exposto, requer o recorrente que a Egrégia JARI:", size=12)

    pedidos = [
        f"a) Conheça do presente recurso, por tempestivo, adequado e devidamente fundamentado;",
        f"b) Reconheça as nulidades formais apontadas no Auto de Infração nº {auto};",
        f"c) Julgue PROCEDENTE o presente recurso, determinando o CANCELAMENTO do Auto de Infração e de todos os seus efeitos, incluindo a pontuação na CNH e a multa pecuniária de R$ 49,00;",
        f"d) Caso não seja o entendimento do Colegiado, que ao menos seja reconhecida a atenuante do art. 267 do CTB, reduzindo a penalidade ao mínimo legal.",
    ]
    for pedido in pedidos:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(1)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(pedido)
        r.font.size = Pt(12)

    doc.add_paragraph()
    _add_para(doc, "Termos em que pede e espera deferimento.", size=12)
    doc.add_paragraph()
    doc.add_paragraph()
    _add_para(doc, f"{estado_nome.split('/')[0] if '/' in estado_nome else estado_nome}, {data_hoje}.",
              size=12, align=WD_ALIGN_PARAGRAPH.RIGHT)

    doc.add_paragraph()
    doc.add_paragraph()
    doc.add_paragraph()

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("_" * 52).font.size = Pt(12)

    _add_para(doc, nome.upper(), bold=True, size=12, align=WD_ALIGN_PARAGRAPH.CENTER)
    _add_para(doc, f"CPF: {cpf} | Placa do Veículo: {placa.upper()}", size=11, align=WD_ALIGN_PARAGRAPH.CENTER)
    _add_para(doc, "Recorrente", italic=True, size=11, align=WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_paragraph()
    _add_heading(doc, "DOCUMENTOS ANEXOS:", size=11, align=WD_ALIGN_PARAGRAPH.LEFT)
    docs_list = [
        f"• Cópia do Auto de Infração nº {auto}",
        "• Cópia do documento de identidade / CPF do recorrente",
        f"• Cópia do CRLV do veículo (placa {placa.upper()})",
        "• Comprovante de residência",
        "• Outros documentos que entender pertinentes",
    ]
    for d_item in docs_list:
        p = doc.add_paragraph()
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.space_after = Pt(3)
        p.add_run(d_item).font.size = Pt(11)

    # Salvar em bytes
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.read()
