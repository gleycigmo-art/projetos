"""Ajuste de 11/12/2026: CAP semanal com % de lotes que vencem na semana e % já vencidos (Previsão Meta).

Parte do texto ORIGINAL das consultas do arquivo e aplica trocas exatas (cada uma tem de ocorrer 1 vez):
- Tabela_DemandaSemanal: tira o filtro que expurgava Previsão Meta depois da semana e cria "Situação Meta".
- SRC_DEM_SEMANAL: passa "Situação Meta" adiante.
- DEMANDA_MPR (semanal): soma por método os lotes "Vence na semana" e "Já vencido".
- CAP_PROPOSTA: leva essas somas pelo MESMO caminho de "Lotes Criticos" e cria
  "% Vence na Semana" e "% Já Vencido" (sobre a Soma Demanda Media da linha).
Uso: python3 ajuste_vencimento_meta.py Section1.m pasta_saida
"""
import os, re, sys

SRC, OUT = sys.argv[1], sys.argv[2]
os.makedirs(OUT, exist_ok=True)
txt = open(SRC, encoding='utf-8').read()


def corpo(nome):
    m = re.search(r'^shared ' + re.escape(nome) + r' = (.*?);\s*(?=^shared |\Z)', txt, re.S | re.M)
    assert m, nome
    return m.group(1).rstrip()


def troca(s, velho, novo, n=1):
    achou = s.count(velho)
    assert achou == n, f'esperava {n}, achei {achou}: {velho[:80]!r}'
    return s.replace(velho, novo)


# ═════════════════════════ Tabela_DemandaSemanal ═════════════════════════
t = corpo('Tabela_DemandaSemanal')
t = troca(t, '''//    ★ Expurga os lotes cuja Previsão Meta cai DEPOIS do fim da semana da linha
//      (ex.: Semana Chave 202650 = 07/12 a 13/12 → sai tudo com Previsão Meta a partir de 14/12).''',
'''//    ★ 11/12: TODOS os lotes da base entram (o filtro de Previsão Meta foi retirado).
//      A coluna "Situação Meta" só sinaliza o vencimento em relação à Semana Chave da linha:
//      "Já vencido" (antes da segunda) · "Vence na semana" (seg a dom) · "Vence depois" · "Sem previsão".''')
t = troca(t, '''    // ★ NOVO: remove o que tem Previsão Meta depois do domingo da Semana Chave
    //   (sem Previsão Meta preenchida = fica na tabela)
    #"Meta Dentro da Semana" =
        Table.SelectRows(
            #"Previsão Meta Data",
            each [Previsão Meta] = null
                 or [Previsão Meta] <= FimDaSemana([Semana Chave])
        ),
''', '''    // ★ 11/12: nenhum lote é retirado; só classifica a Previsão Meta frente à semana da linha
    #"Situação Meta" =
        Table.AddColumn(
            #"Previsão Meta Data",
            "Situação Meta",
            each
                let
                    Meta = [Previsão Meta],
                    Fim  = FimDaSemana([Semana Chave]),
                    Ini  = Date.AddDays(Fim, -6)
                in
                    if Meta = null then "Sem previsão"
                    else if Meta < Ini then "Já vencido"
                    else if Meta <= Fim then "Vence na semana"
                    else "Vence depois",
            type text
        ),
''')
t = troca(t, '''            #"Meta Dentro da Semana",
            "Status2",''', '''            #"Situação Meta",
            "Status2",''')
t = troca(t, '''"TC levantados?", "Status2", "Previsão Meta"})''', '''"TC levantados?", "Status2", "Previsão Meta", "Situação Meta"})''')

# ═════════════════════════ SRC_DEM_SEMANAL ═════════════════════════
s = corpo('SRC_DEM_SEMANAL')
s = troca(s, '''                {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual"}),''',
'''                {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual", "Situação Meta"}),''')
s = troca(s, '''                {"Qtde de Lotes", type number}, {"Cluster Disp. Atual", type text}})''',
'''                {"Qtde de Lotes", type number}, {"Cluster Disp. Atual", type text},
                {"Situação Meta", type text}})''')

# ═════════════════════════ DEMANDA_MPR ═════════════════════════
d = corpo('DEMANDA_MPR')
# ★ 11/12: "AG" no Cluster Disp. Atual também conta como crítico
d = troca(d, '''    ClustersCriticos = {"CRÍTICO DDE", "CRÍTICO PV"},''',
'''    // ★ 11/12: AG também conta como crítico
    ClustersCriticos = {"CRÍTICO DDE", "CRÍTICO PV", "AG"},''')
d = troca(d, '''            ComCritica  = Table.AddColumn(ComPeriodos, "Demanda_Critica", each null, type nullable number)
        in
            ComCritica,''', '''            ComCritica  = Table.AddColumn(ComPeriodos, "Demanda_Critica", each null, type nullable number),
            // ★ vencimento da Previsão Meta só existe na base semanal
            ComVence    = Table.AddColumn(ComCritica, "Demanda_Vence", each null, type nullable number),
            ComVencido  = Table.AddColumn(ComVence, "Demanda_Vencido", each null, type nullable number)
        in
            ComVencido,''')
d = troca(d, '''                              {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual"}),''',
'''                              {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual", "Situação Meta"}),''')
d = troca(d, '''            GrpSKU      = Table.Group(ComCrit, {"MÉTODO DOCNIX", "Cod"},
                              {{"Qtde_SKU",  each List.Sum([Qtde de Lotes]), type number},
                               {"Crit_SKU",  each List.Sum([Qtde_Crit]),     type number}}),
            GrpMPR      = Table.Group(GrpSKU, {"MÉTODO DOCNIX"},
                              {{"Demanda_Total",   each List.Sum([Qtde_SKU]), type number},
                               {"Demanda_Critica", each List.Sum([Crit_SKU]), type number}}),''',
'''            // ★ lotes que vencem na semana / já vencidos (coluna "Situação Meta" da Tabela_DemandaSemanal)
            ComVence    = Table.AddColumn(ComCrit, "Qtde_Vence",
                              each if [Situação Meta] = "Vence na semana" then [Qtde de Lotes] else 0, type number),
            ComVencido  = Table.AddColumn(ComVence, "Qtde_Vencido",
                              each if [Situação Meta] = "Já vencido" then [Qtde de Lotes] else 0, type number),
            GrpSKU      = Table.Group(ComVencido, {"MÉTODO DOCNIX", "Cod"},
                              {{"Qtde_SKU",     each List.Sum([Qtde de Lotes]), type number},
                               {"Crit_SKU",     each List.Sum([Qtde_Crit]),     type number},
                               {"Vence_SKU",    each List.Sum([Qtde_Vence]),    type number},
                               {"Vencido_SKU",  each List.Sum([Qtde_Vencido]),  type number}}),
            GrpMPR      = Table.Group(GrpSKU, {"MÉTODO DOCNIX"},
                              {{"Demanda_Total",   each List.Sum([Qtde_SKU]),    type number},
                               {"Demanda_Critica", each List.Sum([Crit_SKU]),    type number},
                               {"Demanda_Vence",   each List.Sum([Vence_SKU]),   type number},
                               {"Demanda_Vencido", each List.Sum([Vencido_SKU]), type number}}),''')

# ═════════════════════════ CAP_PROPOSTA ═════════════════════════
c = corpo('CAP_PROPOSTA')
C3 = '"Demanda_MPR", "Demanda_Critica"'
C3N = '"Demanda_MPR", "Demanda_Critica", "Demanda_Vence", "Demanda_Vencido"'
# junção da BASE TC com a demanda
c = troca(c, '''                          {"Demanda_MPR", "Demanda_Critica"}, {"Demanda_MPR", "Demanda_Critica"}),
    BaseTC_ComDemanda''', '''                          {''' + C3N + '''}, {''' + C3N + '''}),
    BaseTC_ComDemanda''')
c = troca(c, '''                          {"Método e versão (DocNix)", "FAM proposta", "Demanda_MPR", "Demanda_Critica"}),''',
'''                          {"Método e versão (DocNix)", "FAM proposta", ''' + C3N + '''}),''')
c = troca(c, '''                          {"Crit_Familia", each List.Sum([Demanda_Critica]),          // ★ lotes críticos
                           type number}}),''', '''                          {"Crit_Familia", each List.Sum([Demanda_Critica]),          // ★ lotes críticos
                           type number},
                          {"Vence_Familia", each List.Sum([Demanda_Vence]),           // ★ vencem na semana
                           type number},
                          {"Vencido_Familia", each List.Sum([Demanda_Vencido]),       // ★ já vencidos
                           type number}}),''')
# funções SomaDemMPR / SomaDemMPRFam
c = troca(c, 'if List.IsEmpty(ColsExist) then [Dem = 0, Crit = null]',
          'if List.IsEmpty(ColsExist) then [Dem = 0, Crit = null, Vence = null, Vencido = null]')
c = troca(c, 'if not Existe then [Dem = 0, Crit = null]',
          'if not Existe then [Dem = 0, Crit = null, Vence = null, Vencido = null]')
c = troca(c, '''                               {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica"} & ColsExist),''',
'''                               {"Método e versão (DocNix)", ''' + C3N + '''} & ColsExist),''')
c = troca(c, '''                               {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica"},
                               "Etapa", "TC_Val"),''', '''                               {"Método e versão (DocNix)", ''' + C3N + '''},
                               "Etapa", "TC_Val"),''')
c = troca(c, '''                                   {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica"}),''',
'''                                   {"Método e versão (DocNix)", ''' + C3N + '''}),''', n=2)
c = troca(c, '''                    [Dem = List.Sum(MPRs[Demanda_MPR]), Crit = List.Sum(MPRs[Demanda_Critica])]''',
'''                    [Dem = List.Sum(MPRs[Demanda_MPR]), Crit = List.Sum(MPRs[Demanda_Critica]),
                     Vence = List.Sum(MPRs[Demanda_Vence]), Vencido = List.Sum(MPRs[Demanda_Vencido])]''', n=2)
c = troca(c, '''                                "Demanda_MPR", "Demanda_Critica", coluna}),''',
'''                                ''' + C3N + ''', coluna}),''')
# linhas fixas (conferências, revisão, dissolutor, MO equipamento)
c = troca(c, '''                       {"PROCESSO", "Demanda_Familia", "Crit_Familia"},
                       List.Transform(ConfRecs, each {_{0}, _{1}[Dem], _{1}[Crit]})),''',
'''                       {"PROCESSO", "Demanda_Familia", "Crit_Familia", "Vence_Familia", "Vencido_Familia"},
                       List.Transform(ConfRecs, each {_{0}, _{1}[Dem], _{1}[Crit], _{1}[Vence], _{1}[Vencido]})),''')
# equipamentos
c = troca(c, '''                      "Dem", {"Demanda_MPR", "Demanda_Critica"}, {"Demanda_MPR", "Demanda_Critica"}),''',
'''                      "Dem", {''' + C3N + '''}, {''' + C3N + '''}),''')
c = troca(c, '''                          {"Crit_Familia",    each List.Sum([Demanda_Critica]), type number}}),''',
'''                          {"Crit_Familia",    each List.Sum([Demanda_Critica]), type number},
                          {"Vence_Familia",   each List.Sum([Demanda_Vence]),   type number},
                          {"Vencido_Familia", each List.Sum([Demanda_Vencido]), type number}}),''')
# expansões dos três cruzamentos
c = troca(c, '''                     {"Demanda_Familia", "Crit_Familia"}, {"Soma Demanda Media", "Crit_Fam"}),''',
'''                     {"Demanda_Familia", "Crit_Familia", "Vence_Familia", "Vencido_Familia"},
                     {"Soma Demanda Media", "Crit_Fam", "Vence_Fam", "Vencido_Fam"}),''')
c = troca(c, '''                     {"Demanda_Familia", "Crit_Familia"}, {"Dem_Conf", "Crit_Conf"}),''',
'''                     {"Demanda_Familia", "Crit_Familia", "Vence_Familia", "Vencido_Familia"},
                     {"Dem_Conf", "Crit_Conf", "Vence_Conf", "Vencido_Conf"}),''')
c = troca(c, '''                      {"Demanda_Familia", "Crit_Familia"}, {"Dem_Equip", "Crit_Equip"}),''',
'''                      {"Demanda_Familia", "Crit_Familia", "Vence_Familia", "Vencido_Familia"},
                      {"Dem_Equip", "Crit_Equip", "Vence_Equip", "Vencido_Equip"}),''')
# escolhe a mesma fonte usada na Soma Demanda Media
c = troca(c, '''                          else null,
                  type number),
    DemFinalSel = Table.RemoveColumns(
                      Table.RenameColumns(CritFinal,''', '''                          else null,
                  type number),
    // ★ vencimento da Previsão Meta: também da MESMA fonte usada na Soma Demanda Media
    VenceFinal = Table.AddColumn(CritFinal, "Lotes Vence Semana",
                  each
                      let
                          T1 = try [Soma Demanda Media],
                          T2 = try [Dem_Conf],
                          T3 = try [Dem_Equip]
                      in
                          if not T1[HasError] and T1[Value] <> null then [Vence_Fam]
                          else if not T2[HasError] and T2[Value] <> null then [Vence_Conf]
                          else if not T3[HasError] and T3[Value] <> null then [Vence_Equip]
                          else null,
                  type number),
    VencidoFinal = Table.AddColumn(VenceFinal, "Lotes Ja Vencidos",
                  each
                      let
                          T1 = try [Soma Demanda Media],
                          T2 = try [Dem_Conf],
                          T3 = try [Dem_Equip]
                      in
                          if not T1[HasError] and T1[Value] <> null then [Vencido_Fam]
                          else if not T2[HasError] and T2[Value] <> null then [Vencido_Conf]
                          else if not T3[HasError] and T3[Value] <> null then [Vencido_Equip]
                          else null,
                  type number),
    DemFinalSel = Table.RemoveColumns(
                      Table.RenameColumns(VencidoFinal,''')
c = troca(c, '''                      {"Soma Demanda Media Old", "Dem_Conf", "Dem_Equip", "Crit_Fam", "Crit_Conf", "Crit_Equip"}),''',
'''                      {"Soma Demanda Media Old", "Dem_Conf", "Dem_Equip", "Crit_Fam", "Crit_Conf", "Crit_Equip",
                       "Vence_Fam", "Vence_Conf", "Vence_Equip", "Vencido_Fam", "Vencido_Conf", "Vencido_Equip"}),''')
# colunas de %
c = troca(c, '''                       then [Lotes Criticos] / [Soma Demanda Media]
                       else null,
                  Percentage.Type),
''', '''                       then [Lotes Criticos] / [Soma Demanda Media]
                       else null,
                  Percentage.Type),

    // ★ % dos lotes da semana com Previsão Meta DENTRO da semana (seg a dom) e % JÁ VENCIDOS
    //   (meta antes da segunda), sobre a Soma Demanda Media. Só na visão Semanal; na Mensal, em branco
    PctVence = Table.AddColumn(PctCrit, "% Vence na Semana",
                  each if [Lotes Vence Semana] <> null
                        and [Soma Demanda Media] <> null and [Soma Demanda Media] <> 0
                       then [Lotes Vence Semana] / [Soma Demanda Media]
                       else null,
                  Percentage.Type),
    PctVencido = Table.AddColumn(PctVence, "% Já Vencido",
                  each if [Lotes Ja Vencidos] <> null
                        and [Soma Demanda Media] <> null and [Soma Demanda Media] <> 0
                       then [Lotes Ja Vencidos] / [Soma Demanda Media]
                       else null,
                  Percentage.Type),
''')
c = troca(c, '    Arredondado = Table.TransformColumns(PctCrit, {', '    Arredondado = Table.TransformColumns(PctVencido, {')
c = troca(c, '''                      {"% Críticos",         each if _ = null then null else Number.Round(_, 4), Percentage.Type}}),''',
'''                      {"% Críticos",         each if _ = null then null else Number.Round(_, 4), Percentage.Type},
                      {"% Vence na Semana",  each if _ = null then null else Number.Round(_, 4), Percentage.Type},
                      {"% Já Vencido",       each if _ = null then null else Number.Round(_, 4), Percentage.Type}}),''')
c = troca(c, '''                      "TAKT", "TC MEDIO", "FIFO", "% Críticos"}),''',
'''                      "TAKT", "TC MEDIO", "FIFO", "% Críticos", "% Vence na Semana", "% Já Vencido"}),''')
c = troca(c, '''                {"FAM proposta", "CM_Min_Total", "Lotes Criticos"}),''',
'''                {"FAM proposta", "CM_Min_Total", "Lotes Criticos", "Lotes Vence Semana", "Lotes Ja Vencidos"}),''')
assert 'Demanda_Critica"}' not in c.replace('"Demanda_Critica", "Demanda_Vence"', ''), 'sobrou ponto sem Vence'

for nome, corpo_novo in (('Tabela_DemandaSemanal', t), ('SRC_DEM_SEMANAL', s), ('DEMANDA_MPR', d), ('CAP_PROPOSTA', c)):
    sem_coment = '\n'.join(l.split('//')[0] for l in corpo_novo.splitlines())
    for a, b in ('()', '{}', '[]'):
        assert sem_coment.count(a) == sem_coment.count(b), (nome, a)
    open(os.path.join(OUT, nome + '.m'), 'w', encoding='utf-8').write(corpo_novo + '\n')
    print(nome, len(corpo_novo.splitlines()), 'linhas')
