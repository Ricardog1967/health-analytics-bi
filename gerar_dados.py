import random
import math
import zipfile
import xml.sax.saxutils as saxutils


def simular_dados_saude(n_beneficiarios=3000):
    random.seed(42)

    carteiras = ["Carteira Corporativa A", "Carteira Corporativa B", "Carteira Corporativa C", "Carteira Corporativa D"]
    pesos_cart = [0.40, 0.25, 0.20, 0.15]

    vinculos_lista = ["Titular", "Dependente Cônjuge", "Dependente Filho(a)"]
    pesos_vinc = [0.52, 0.22, 0.26]

    planos_lista = ["Executivo", "Especial", "Enfermaria", "Apartamento"]
    pesos_planos = [0.15, 0.25, 0.35, 0.25]

    condicoes_lista = [
        "Nenhuma", "Hipertensão Arterial", "Diabetes Mellitus Tipo 2",
        "Cardiopatia Crônica", "DPOC / Asma", "Saúde Mental / Depressão", "Oncologia"
    ]

    aba_beneficiarios = [[
        "ID_Beneficiario", "Carteira", "Vinculo", "Idade", "Faixa_Etaria", "Sexo",
        "Tipo_Plano", "Status", "Condicao_Cronica", "Nivel_Risco",
        "Programa_Elegivel", "Criterio_Elegibilidade", "Receita_Mensal_R$",
        "Custo_Mensal_PMPM_R$", "Custo_Total_Anual_R$"
    ]]

    aba_utilizacao = [[
        "ID_Beneficiario", "Carteira", "Qtd_Consultas_12m", "Qtd_Exames_12m",
        "Idas_Pronto_Socorro_12m", "Internacoes_12m", "Custo_Consultas_R$",
        "Custo_Exames_R$", "Custo_PS_Internacao_R$"
    ]]

    for i in range(n_beneficiarios):
        vid = f"VIDA-{10000 + i}"
        carteira = random.choices(carteiras, weights=pesos_cart)[0]
        vinculo = random.choices(vinculos_lista, weights=pesos_vinc)[0]

        if vinculo == "Dependente Filho(a)":
            idade = random.randint(0, 23)
        else:
            faixa_sort = random.choices([1, 2, 3, 4], weights=[0.30, 0.38, 0.22, 0.10])[0]
            if faixa_sort == 1:
                idade = random.randint(18, 34)
            elif faixa_sort == 2:
                idade = random.randint(35, 49)
            elif faixa_sort == 3:
                idade = random.randint(50, 64)
            else:
                idade = random.randint(65, 87)

        if idade <= 17:
            faixa_etaria = "0-17"
        elif idade <= 34:
            faixa_etaria = "18-34"
        elif idade <= 49:
            faixa_etaria = "35-49"
        elif idade <= 64:
            faixa_etaria = "50-64"
        elif idade <= 79:
            faixa_etaria = "65-79"
        else:
            faixa_etaria = "80+"

        sexo = random.choices(["Feminino", "Masculino"], weights=[0.53, 0.47])[0]
        plano = random.choices(planos_lista, weights=pesos_planos)[0]
        status = random.choices(["Ativo", "Inativo"], weights=[0.95, 0.05])[0]

        if idade < 25:
            condicao = random.choices(condicoes_lista, weights=[0.84, 0.03, 0.01, 0.01, 0.05, 0.05, 0.01])[0]
        elif idade < 50:
            condicao = random.choices(condicoes_lista, weights=[0.58, 0.16, 0.09, 0.03, 0.05, 0.07, 0.02])[0]
        else:
            condicao = random.choices(condicoes_lista, weights=[0.28, 0.28, 0.18, 0.11, 0.06, 0.05, 0.04])[0]

        consultas = max(0, int(random.gauss(3.4, 1.8)))
        exames = max(0, int(random.gauss(6.1, 2.5)))
        ps = max(0, int(random.expovariate(1.1)))
        internacao = 1 if (condicao in ["Cardiopatia Crônica", "Oncologia"] and random.random() < 0.22) or (condicao != "Nenhuma" and random.random() < 0.10) or (random.random() < 0.025) else 0

        base_rec = 490 if idade < 35 else (860 if idade < 55 else 1580)
        receita_mensal = round(base_rec * random.uniform(0.92, 1.15), 2)

        custo_base = math.exp(random.gauss(5.7, 0.75))
        custo_cronico = 2100 if condicao != "Nenhuma" else 0
        custo_onco = 18000 if condicao == "Oncologia" else 0
        custo_int = internacao * random.uniform(7500, 26000)
        custo_anual = round(custo_base + custo_cronico + custo_onco + custo_int, 2)
        custo_pmpm = round(custo_anual / 12, 2)

        if condicao == "Oncologia" or internacao > 0 or custo_anual > 15000:
            risco = "Alto Risco"
            programa = "Gerenciamento de Casos Complexos"
            criterio = "Internação recente / Alto custo / Oncologia"
        elif condicao in ["Cardiopatia Crônica", "Diabetes Mellitus Tipo 2", "Hipertensão Arterial", "DPOC / Asma"]:
            risco = "Médio Risco"
            programa = "Monitoramento de Crônicos (Linha de Cuidado)"
            criterio = f"Portador de {condicao}"
        elif ps >= 3:
            risco = "Médio Risco"
            programa = "Orientação Médica & Telemedicina (Hiperutilizador PS)"
            criterio = f"{ps} idas ao PS nos últimos 12m"
        elif sexo == "Feminino" and 20 <= idade <= 40 and random.random() < 0.12:
            risco = "Baixo Risco"
            programa = "Programa Gestante Segura"
            criterio = "Acompanhamento pré-natal identificado"
        elif idade >= 60:
            risco = "Médio Risco"
            programa = "Atenção Integral à Longevidade"
            criterio = "Beneficiário 60+ preventivo"
        else:
            risco = "Baixo Risco"
            programa = "Promoção à Saúde & Check-up Anual"
            criterio = "Prevenção primária"

        aba_beneficiarios.append([
            vid, carteira, vinculo, idade, faixa_etaria, sexo, plano, status,
            condicao, risco, programa, criterio, receita_mensal, custo_pmpm, custo_anual
        ])

        c_cons = round(consultas * random.uniform(110, 180), 2)
        c_exam = round(exames * random.uniform(65, 140), 2)
        c_ps_int = round(max(0.0, custo_anual - (c_cons + c_exam)), 2)

        aba_utilizacao.append([
            vid, carteira, consultas, exames, ps, internacao, c_cons, c_exam, c_ps_int
        ])

    aba_regras = [
        ["Programa", "Publico_Alvo", "Regra_Clinica_Financeira", "Meta_Adesao_%", "Impacto_Esperado"],
        ["Gerenciamento de Casos Complexos", "Alto Risco", "Internação >= 1 OU Custo Anual > R$ 15.000 OU Oncologia", 85, "Redução de 18% em reinternações"],
        ["Monitoramento de Crônicos (Linha de Cuidado)", "Médio Risco", "Diagnóstico de Hipertensão, Diabetes, Cardiopatia ou DPOC", 75, "Estabilização clínica e redução de idas ao PS"],
        ["Orientação Médica & Telemedicina (Hiperutilizador PS)", "Médio Risco", "3 ou mais idas ao Pronto-Socorro nos últimos 12 meses sem internação", 70, "Redução de 30% no uso indevido de PS"],
        ["Programa Gestante Segura", "Baixo/Médio Risco", "Sexo Feminino, 20 a 40 anos com abertura de pré-natal", 90, "Redução de partos prematuros e UTI Neonatal"],
        ["Atenção Integral à Longevidade", "Médio Risco", "Idade >= 60 anos sem acompanhamento crônico ativo", 65, "Prevenção de quedas e descompensações"],
        ["Promoção à Saúde & Check-up Anual", "Baixo Risco", "Beneficiários ativos sem comorbidades mapeadas", 50, "Rastreamento precoce e engajamento"]
    ]

    return aba_beneficiarios, aba_utilizacao, aba_regras
def col_letra(idx):
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def gerar_xml_planilha(linhas):
    xml = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://openxmlformats.org"><sheetData>'
    ]
    for r_idx, linha in enumerate(linhas, start=1):
        xml.append(f'<row r="{r_idx}">')
        for c_idx, val in enumerate(linha, start=1):
            ref = f"{col_letra(c_idx)}{r_idx}"
            if isinstance(val, (int, float)):
                xml.append(f'<c r="{ref}"><v>{val}</v></c>')
            else:
                txt = saxutils.escape(str(val))
                xml.append(f'<c r="{ref}" t="inlineStr"><is><t>{txt}</t></is></c>')
        xml.append('</row>')
    xml.append('</sheetData></worksheet>')
    return "".join(xml)


def exportar_excel(nome_arquivo="base_health_analytics.xlsx"):
    aba_beneficiarios, aba_utilizacao, aba_regras = simular_dados_saude(3000)

    content_types = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://openxmlformats.org">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>'
    )

    rels_raiz = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://openxmlformats.org">'
        '<Relationship Id="rId1" Type="http://openxmlformats.org" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<workbook xmlns="http://openxmlformats.org" xmlns:r="http://openxmlformats.org">'
        '<sheets>'
        '<sheet name="Beneficiarios" sheetId="1" r:id="rId1"/>'
        '<sheet name="Utilizacao_Sinistros" sheetId="2" r:id="rId2"/>'
        '<sheet name="Regras_Elegibilidade" sheetId="3" r:id="rId3"/>'
        '</sheets>'
        '</workbook>'
    )

    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://openxmlformats.org">'
        '<Relationship Id="rId1" Type="http://openxmlformats.org/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://openxmlformats.org/worksheet" Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" Type="http://openxmlformats.org/worksheet" Target="worksheets/sheet3.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(nome_arquivo, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels_raiz)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/worksheets/sheet1.xml", gerar_xml_planilha(aba_beneficiarios))
        zf.writestr("xl/worksheets/sheet2.xml", gerar_xml_planilha(aba_utilizacao))
        zf.writestr("xl/worksheets/sheet3.xml", gerar_xml_planilha(aba_regras))

    print(f"Planilha '{nome_arquivo}' criada com sucesso!")


if __name__ == "__main__":
    exportar_excel()
