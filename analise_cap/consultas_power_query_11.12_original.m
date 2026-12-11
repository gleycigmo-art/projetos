section Section1;

shared FONTES_TC = let
    // ★ FONTE ÚNICA da BASE TC e das tabelas de campanha/skip.
    //   A BASE TC (≈4.700 linhas x 76 colunas) é lida UMA vez por atualização
    //   e reaproveitada por BASE_TC_CAMP, TC_COM_CAMPANHA, CAP_PROPOSTA,
    //   MAPA_LINHAS e SOMA TEMPOS TOTAIS (antes cada uma lia a tabela de novo).
    Tabelas    = Excel.CurrentWorkbook(),

    TC         = Table.Buffer(Tabelas{[Name="Tabela_BASE_TC"]}[Content]),
    Camp       = Table.Buffer(Tabelas{[Name="Tabela_BD_CAMPANHA"]}[Content]),
    Skip       = Table.Buffer(Tabelas{[Name="Tabela_SKIP_IMP"]}[Content]),
    Lotes_Camp = Table.Buffer(Tabelas{[Name="Tabela_Lotes_Campanha"]}[Content]),
    FamEquip   = Table.Buffer(Tabelas{[Name="FAMILIAS_EQUIPAMENTO"]}[Content]),

    Camp_Dedup = Table.Buffer(Table.Distinct(Camp, {"CÓD"})),
    Skip_Dedup = Table.Buffer(Table.Distinct(Skip, {"MPR"})),

    // da BASE TC só as 7 colunas que TC_COM_CAMPANHA e CAP_PROPOSTA usam no bloco de equipamentos
    TC_Orig    = Table.Buffer(Table.SelectColumns(TC,
                     {"Método e versão (DocNix)", "Equipamento Proposto", "FAM proposta",
                      "12 - Nº INJEÇÕES PADRÃO - LEITURA",
                      "12 - TEMPO PADRÃO (CORRIDA) - LEITURA",
                      "13 - Nº INJEÇÕES AMOSTRA/ DILUENTE/ PLACEBO - LEITURA",
                      "13 - TEMPO AMOSTRA/ DILUENTE/ PLACEBO (CORRIDA) - LEITURA"},
                     MissingField.Ignore))
in
    [
        TC         = TC,
        Camp       = Camp,
        Skip       = Skip,
        Camp_Dedup = Camp_Dedup,
        Skip_Dedup = Skip_Dedup,
        Lotes_Camp = Lotes_Camp,
        TC_Orig    = TC_Orig,
        FamEquip   = FamEquip
    ]
;

shared SRC_DEMANDA = let
    Fonte = Excel.CurrentWorkbook(){[Name="Tabela_DEMANDA"]}[Content]
in
    Fonte;

shared BASE_TC_CAMP = let
    // ★ lê da FONTES_TC (BASE TC já em memória; nenhuma leitura nova da planilha)
    TC    = FONTES_TC[TC],
    Camp  = FONTES_TC[Camp],
    Skip  = FONTES_TC[Skip],
 
    J1    = Table.NestedJoin(TC,
                {"Método e versão (DocNix)"}, Camp,
                {"CÓD"}, "Camp", JoinKind.LeftOuter),
    E1    = Table.ExpandTableColumn(J1, "Camp",
                {"QTD LOTES CAMPANHA"}, {"Lotes_Campanha"}),
    J2    = Table.NestedJoin(E1,
                {"Método e versão (DocNix)"}, Skip,
                {"MPR"}, "Skip", JoinKind.LeftOuter),
    E2    = Table.ExpandTableColumn(J2, "Skip",
                {"Qtde Lotes Skip"}, {"Lotes_Skip"}),
    N1    = Table.AddColumn(E2, "N_Camp",
                each if [Lotes_Campanha] = null or [Lotes_Campanha] < 1
                     then 1 else [Lotes_Campanha], type number),
    N2    = Table.AddColumn(N1, "N_Skip",
                each if [Lotes_Skip] = null or [Lotes_Skip] < 1
                     then 1 else [Lotes_Skip], type number),
    N3    = Table.AddColumn(N2, "EhSkip",
                each [#"FAM proposta"] = "Impureza Skip Test",
                type logical),
 
    // ★ OTIMIZADO: guardado em memória — a TC_COM_CAMPANHA usa esta base em 8 blocos
    //   e antes relia a BASE TC inteira (e refazia as junções) em cada um
    Resultado = Table.Buffer(N3)
in
    Resultado

;

shared DEMANDA_MPR = let
    NivelDeVisao = FILTRO_PERIODO[NivelDeVisao],
 
    // Clusters considerados críticos (comparação sem diferenciar maiúsc./minúsc. e espaços)
    ClustersCriticos = {"CRÍTICO DDE", "CRÍTICO PV"},
 
    // ===================== RAMO MENSAL =====================
    ResultadoMensal =
        let
            Fonte       = SRC_DEMANDA,
            MesesAtivos = FILTRO_PERIODO[MesesAtivos],
            NumPeriodos = List.Count(MesesAtivos),
            ColsFixas   = {"CONSIDERAR?", "MÉTODO DOCNIX", "CÓD"},
            Filtrado    = Table.SelectRows(Fonte, each [#"CONSIDERAR?"] = "SIM"),
            ColsSel     = Table.SelectColumns(Filtrado, ColsFixas & MesesAtivos),
            Unpivot     = Table.UnpivotOtherColumns(ColsSel, ColsFixas, "Mês", "Qtde"),
            UnpivotNum  = Table.TransformColumnTypes(Unpivot, {{"Qtde", type number}}),
            GrpSKU      = Table.Group(UnpivotNum, {"MÉTODO DOCNIX", "CÓD"},
                              {{"Qtde_SKU", each List.Sum([Qtde]), type number}}),
            GrpMPR      = Table.Group(GrpSKU, {"MÉTODO DOCNIX"},
                              {{"Demanda_Total", each List.Sum([Qtde_SKU]), type number}}),
            ComMedia    = Table.AddColumn(GrpMPR, "Demanda_MPR", each [Demanda_Total] / NumPeriodos, type number),
            ComPeriodos = Table.AddColumn(ComMedia, "Num_Meses", each NumPeriodos, type number),
            // ★ classificação de cluster só existe na base semanal
            ComCritica  = Table.AddColumn(ComPeriodos, "Demanda_Critica", each null, type nullable number)
        in
            ComCritica,
 
    // ===================== RAMO SEMANAL =====================
    ResultadoSemanal =
        let
            SemanaChave = FILTRO_PERIODO[SemanaChave],
            // ★ lê a tabela semanal já carregada na pasta (sem ir ao SharePoint)
            Colunas     = Table.SelectColumns(SRC_DEM_SEMANAL,
                              {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual"}),
            Filtrado    = Table.SelectRows(Colunas, each [#"Semana Chave"] = SemanaChave),
            // ★ lotes críticos da linha (Crítico DDE / Crítico PV)
            ComCrit     = Table.AddColumn(Filtrado, "Qtde_Crit",
                              each let c = [#"Cluster Disp. Atual"]
                                   in if c <> null
                                         and List.Contains(ClustersCriticos, Text.Upper(Text.Trim(Text.From(c))))
                                      then [Qtde de Lotes] else 0,
                              type number),
            GrpSKU      = Table.Group(ComCrit, {"MÉTODO DOCNIX", "Cod"},
                              {{"Qtde_SKU",  each List.Sum([Qtde de Lotes]), type number},
                               {"Crit_SKU",  each List.Sum([Qtde_Crit]),     type number}}),
            GrpMPR      = Table.Group(GrpSKU, {"MÉTODO DOCNIX"},
                              {{"Demanda_Total",   each List.Sum([Qtde_SKU]), type number},
                               {"Demanda_Critica", each List.Sum([Crit_SKU]), type number}}),
            ComMedia    = Table.AddColumn(GrpMPR, "Demanda_MPR", each [Demanda_Total], type number),
            ComPeriodos = Table.AddColumn(ComMedia, "Num_Meses", each 1, type number)
        in
            ComPeriodos,
 
    // Resultado guardado em memória — TC_COM_CAMPANHA e CAP_PROPOSTA cruzam com esta tabela várias vezes
    Resultado = Table.Buffer(if NivelDeVisao = "Semanal" then ResultadoSemanal else ResultadoMensal)
in
    Resultado;

shared SRC_LIBERADOS = let
    // Liberados do mês = lotes da Lotes_Mes com DU no mês (mesma regra do antigo Liberados_Mes)
    Lib = Table.SelectRows(SRC_LOTES, each [Data DU] <> null),
    Sel = Table.SelectColumns(Lib, {"Lote PA", "Cod", "Data DU", "STATUS ATUAL"}),
    Ren = Table.RenameColumns(Sel, {{"STATUS ATUAL", "STATUS"}})
in
    Table.Buffer(Ren);

shared MAPA_LINHAS = let
    // Liga cada método às linhas do Heijunka, com a MESMA regra da CAP:
    // família proposta, conferências, equipamento de bancada, dissolutor,
    // MO equipamento, revisão final e equipamento HPLC/CG (CRLQ/CRGS)
    CONF_Etapa = "7 - CONFERÊNCIA DO PREPARO - BANCADA",
    Et8        = "8 - TEMPO DO DISSOLUTOR - BANCADA",
    Et9        = "9 - MONTAGEM DO EQUIPAMENTO - LEITURA",
    Et10       = "10 - CONFERÊNCIA EQUIPAMENTO - LEITURA",
    Et14       = "14 - PROCESSAMENTO DA CORRIDA - LEITURA",
    Et15       = "15 - CONFERÊNCIA PROCESSAMENTO DA CORRIDA",
    Et16       = "16 - REVISÃO LAUDO - REVISÃO",
    ColsEsp    = {"SPCT0071 - AA", "ICP", "SPCT - IV", "SPCT - UV"},

    // ★ lê da BASE TC só as 14 colunas usadas (mais leve que passar pela BASE_TC_CAMP)
    Fonte = FONTES_TC[TC],   // ★ BASE TC já em memória (FONTES_TC)
    Base  = Table.SelectColumns(Fonte,
                {"Método e versão (DocNix)", "FAM proposta", "Equipamento Proposto",
                 CONF_Etapa, Et8, Et9, Et10, Et14, Et15, Et16} & ColsEsp,
                MissingField.Ignore),
    Cols  = Table.ColumnNames(Base),

    // a linha da BASE TC tem tempo em alguma das etapas?
    TemEtapa = (r as record, etapas as list) as logical =>
        List.AnyTrue(
            List.Transform(List.Intersect({etapas, Cols}),
                (c) => let v = Record.Field(r, c) in v <> null and v <> 0 and v <> "")),

    ComLinhas = Table.AddColumn(Base, "LINHAS", each
        let
            f  = [#"FAM proposta"],
            eq = [Equipamento Proposto]
        in
            List.RemoveNulls({
                if f <> null and f <> "" and f <> "Terceirizado" then f else null,
                if TemEtapa(_, {CONF_Etapa})
                    then (if f = "Fam PI/TF" then "MO CONFERÊNCIA PI/TF" else "MO CONFERÊNCIA BANCADA")
                    else null,
                if TemEtapa(_, {Et10, Et15}) then "MO CONFERÊNCIA EQUIPAMENTO" else null,
                if TemEtapa(_, ColsEsp)      then "MO EQUIPAMENTO BANCADA"     else null,
                if TemEtapa(_, {Et16})       then "REVISÃO FINAL"              else null,
                if TemEtapa(_, {Et8})        then "DISSOLUTOR"                 else null,
                if TemEtapa(_, {Et9, Et14})  then "MO EQUIPAMENTO"             else null,
                if eq is text and (Text.StartsWith(eq, "CRLQ") or Text.StartsWith(eq, "CRGS"))
                    then eq else null
            })),

    Sel  = Table.SelectColumns(ComLinhas, {"Método e versão (DocNix)", "LINHAS"}),
    Exp  = Table.ExpandListColumn(Sel, "LINHAS"),
    Ren  = Table.RenameColumns(Exp, {{"Método e versão (DocNix)", "MÉTODO DOCNIX"}, {"LINHAS", "LINHA"}}),
    Dist = Table.Distinct(Table.SelectRows(Ren, each [LINHA] <> null and [#"MÉTODO DOCNIX"] <> null))
in
    Table.Buffer(Dist)
;

shared #"SOMA TEMPOS TOTAIS" = let
    Fonte = FONTES_TC[TC],   // ★ BASE TC já em memória (FONTES_TC)
 
    // ★ OTIMIZADO: seleciona só as colunas usadas ANTES de tipar
    //   (antes tipava as 117 colunas da BASE TC e descartava a maioria)
    ColunasUsadas = Table.SelectColumns(Fonte, {
            "Método e versão (DocNix)",
            "Descrição Metodo",
            "Teste original",
            "SPCT0071 - AA",
            "ICP",
            "SPCT - IV",
            "SPCT - UV",
            "1 - PREPARO (PADRÃO E SOLUÇÕES) - BANCADA",
            "2 - PREPARO AMOSTRA - BANCADA",
            "3 - ANÁLISE FQ - BANCADA",
            "4 - TEMPO DE REPOUSO - BANCADA",
            "5 - TEMPOS DE INTRUMENTOS - BANCADA",
            "6 - FINALIZAÇÃO DOS DADOS - BANCADA",
            "7 - CONFERÊNCIA DO PREPARO - BANCADA",
            "8 - TEMPO DO DISSOLUTOR - BANCADA",
            "9 - MONTAGEM DO EQUIPAMENTO - LEITURA",
            "10 - CONFERÊNCIA EQUIPAMENTO - LEITURA",
            "11 - TEMPO CONDICIONAMENTO - LEITURA",
            "12 - Nº INJEÇÕES PADRÃO - LEITURA",
            "12 - TEMPO PADRÃO (CORRIDA) - LEITURA",
            "13 - Nº INJEÇÕES AMOSTRA/ DILUENTE/ PLACEBO - LEITURA",
            "13 - TEMPO AMOSTRA/ DILUENTE/ PLACEBO (CORRIDA) - LEITURA",
            "14 - PROCESSAMENTO DA CORRIDA - LEITURA",
            "15 - CONFERÊNCIA PROCESSAMENTO DA CORRIDA",
            "16 - REVISÃO LAUDO - REVISÃO"
        }),
 
    #"Tipo Alterado" = Table.TransformColumnTypes(ColunasUsadas, {
            {"Método e versão (DocNix)", type text},
            {"Descrição Metodo", type text},
            {"Teste original", type text},
            {"SPCT0071 - AA", type any},
            {"ICP", type any},
            {"SPCT - IV", Int64.Type},
            {"SPCT - UV", Int64.Type},
            {"1 - PREPARO (PADRÃO E SOLUÇÕES) - BANCADA", Int64.Type},
            {"2 - PREPARO AMOSTRA - BANCADA", Int64.Type},
            {"3 - ANÁLISE FQ - BANCADA", Int64.Type},
            {"4 - TEMPO DE REPOUSO - BANCADA", Int64.Type},
            {"5 - TEMPOS DE INTRUMENTOS - BANCADA", Int64.Type},
            {"6 - FINALIZAÇÃO DOS DADOS - BANCADA", Int64.Type},
            {"7 - CONFERÊNCIA DO PREPARO - BANCADA", Int64.Type},
            {"8 - TEMPO DO DISSOLUTOR - BANCADA", Int64.Type},
            {"9 - MONTAGEM DO EQUIPAMENTO - LEITURA", Int64.Type},
            {"10 - CONFERÊNCIA EQUIPAMENTO - LEITURA", Int64.Type},
            {"11 - TEMPO CONDICIONAMENTO - LEITURA", Int64.Type},
            {"12 - Nº INJEÇÕES PADRÃO - LEITURA", Int64.Type},
            {"12 - TEMPO PADRÃO (CORRIDA) - LEITURA", type number},
            {"13 - Nº INJEÇÕES AMOSTRA/ DILUENTE/ PLACEBO - LEITURA", Int64.Type},
            {"13 - TEMPO AMOSTRA/ DILUENTE/ PLACEBO (CORRIDA) - LEITURA", type number},
            {"14 - PROCESSAMENTO DA CORRIDA - LEITURA", Int64.Type},
            {"15 - CONFERÊNCIA PROCESSAMENTO DA CORRIDA", Int64.Type},
            {"16 - REVISÃO LAUDO - REVISÃO", Int64.Type}
        }),
 
    #"Personalização Adicionada" = Table.AddColumn(#"Tipo Alterado", "12 - TEMPO PADRÃO", each [#"12 - Nº INJEÇÕES PADRÃO - LEITURA"]*[#"12 - TEMPO PADRÃO (CORRIDA) - LEITURA"]),
 
    #"Outras Colunas Removidas" = Table.SelectColumns(#"Personalização Adicionada",{"Método e versão (DocNix)", "Descrição Metodo", "Teste original", "SPCT0071 - AA", "ICP", "SPCT - IV", "SPCT - UV", "1 - PREPARO (PADRÃO E SOLUÇÕES) - BANCADA", "2 - PREPARO AMOSTRA - BANCADA", "3 - ANÁLISE FQ - BANCADA", "4 - TEMPO DE REPOUSO - BANCADA", "5 - TEMPOS DE INTRUMENTOS - BANCADA", "6 - FINALIZAÇÃO DOS DADOS - BANCADA", "7 - CONFERÊNCIA DO PREPARO - BANCADA", "8 - TEMPO DO DISSOLUTOR - BANCADA", "9 - MONTAGEM DO EQUIPAMENTO - LEITURA", "10 - CONFERÊNCIA EQUIPAMENTO - LEITURA", "11 - TEMPO CONDICIONAMENTO - LEITURA", "12 - Nº INJEÇÕES PADRÃO - LEITURA", "12 - TEMPO PADRÃO (CORRIDA) - LEITURA", "13 - Nº INJEÇÕES AMOSTRA/ DILUENTE/ PLACEBO - LEITURA", "13 - TEMPO AMOSTRA/ DILUENTE/ PLACEBO (CORRIDA) - LEITURA", "14 - PROCESSAMENTO DA CORRIDA - LEITURA", "15 - CONFERÊNCIA PROCESSAMENTO DA CORRIDA", "16 - REVISÃO LAUDO - REVISÃO", "12 - TEMPO PADRÃO"}),
 
    // ── guarda a base antes do filtro, para não perder métodos ────────────────
    BaseBuf = Table.Buffer(#"Outras Colunas Removidas"),
 
    // ── descrição vem da base COMPLETA, não do agrupamento ───────────────────
    TodosMetodos =
        Table.Group(
            Table.SelectColumns(BaseBuf, {"Método e versão (DocNix)", "Descrição Metodo"}),
            {"Método e versão (DocNix)"},
            {
                {"Descrição Metodo",
                 each List.First(List.RemoveNulls([Descrição Metodo]), null),
                 type text}
            }
        ),
 
    MetodosCheck =
        List.Buffer(
            List.Distinct(
                Table.SelectRows(
                    BaseBuf,
                    each [Teste original] <> null
                         and Text.StartsWith([Teste original], "Check")
                )[#"Método e versão (DocNix)"]
            )
        ),
 
    #"Linhas Filtradas" = Table.SelectRows(BaseBuf, each [Teste original] = null or not Text.StartsWith([Teste original], "Check")),
 
    #"Personalização Adicionada1" = Table.AddColumn(#"Linhas Filtradas", "13 - TEMPO AMOSTRA", each [#"13 - Nº INJEÇÕES AMOSTRA/ DILUENTE/ PLACEBO - LEITURA"]*[#"13 - TEMPO AMOSTRA/ DILUENTE/ PLACEBO (CORRIDA) - LEITURA"]),
 
    #"Colunas Removidas" = Table.RemoveColumns(#"Personalização Adicionada1",{"12 - Nº INJEÇÕES PADRÃO - LEITURA", "12 - TEMPO PADRÃO (CORRIDA) - LEITURA", "13 - Nº INJEÇÕES AMOSTRA/ DILUENTE/ PLACEBO - LEITURA", "13 - TEMPO AMOSTRA/ DILUENTE/ PLACEBO (CORRIDA) - LEITURA"}),
 
    #"Tipo Alterado2" = Table.TransformColumnTypes(#"Colunas Removidas",{{"SPCT0071 - AA", Int64.Type}, {"ICP", Int64.Type}, {"13 - TEMPO AMOSTRA", Int64.Type}, {"12 - TEMPO PADRÃO", Int64.Type}}),
 
    #"Personalização Adicionada2" = Table.AddColumn(#"Tipo Alterado2", "SOMA BANCADA", each List.Sum({
    [#"SPCT0071 - AA"],
    [ICP],
    [#"SPCT - IV"],
    [#"SPCT - UV"],
    [#"1 - PREPARO (PADRÃO E SOLUÇÕES) - BANCADA"],
    [#"2 - PREPARO AMOSTRA - BANCADA"],
    [#"3 - ANÁLISE FQ - BANCADA"],
    [#"5 - TEMPOS DE INTRUMENTOS - BANCADA"],
    [#"6 - FINALIZAÇÃO DOS DADOS - BANCADA"],
    [#"7 - CONFERÊNCIA DO PREPARO - BANCADA"],
    [#"8 - TEMPO DO DISSOLUTOR - BANCADA"]
}), type number),
 
    #"Personalização Adicionada3" = Table.AddColumn(#"Personalização Adicionada2", "SOMA EQUIPAMENTO", each List.Sum({
    [#"9 - MONTAGEM DO EQUIPAMENTO - LEITURA"],
    [#"10 - CONFERÊNCIA EQUIPAMENTO - LEITURA"],
    [#"11 - TEMPO CONDICIONAMENTO - LEITURA"],
    [#"14 - PROCESSAMENTO DA CORRIDA - LEITURA"],
    [#"15 - CONFERÊNCIA PROCESSAMENTO DA CORRIDA"],
    [#"12 - TEMPO PADRÃO"],
    [#"13 - TEMPO AMOSTRA"]
}), type number),
 
    #"Personalização Adicionada4" = Table.AddColumn(#"Personalização Adicionada3", "TEMPO TOTAL", each List.Sum({
    [#"SOMA BANCADA"],
    [#"SOMA EQUIPAMENTO"],
    [#"4 - TEMPO DE REPOUSO - BANCADA"],
    [#"16 - REVISÃO LAUDO - REVISÃO"]
}), type number),
 
    // ★ NOVO ── mesmo racional do TEMPO TOTAL, sem o item 4 (repouso) ──────────
    #"Personalização Adicionada5" = Table.AddColumn(#"Personalização Adicionada4", "TEMPO TOTAL SEM REPOUSO", each List.Sum({
    [#"SOMA BANCADA"],
    [#"SOMA EQUIPAMENTO"],
    [#"16 - REVISÃO LAUDO - REVISÃO"]
}), type number),
 
    #"Linhas Agrupadas" = Table.Group(
    #"Personalização Adicionada5",                                           // ★ NOVO (antes: Adicionada4)
    {"Método e versão (DocNix)"},
    {
        {"TOTAL SOMA BANCADA", each List.Sum([SOMA BANCADA]), type number},
        {"TOTAL SOMA EQUIPAMENTO", each List.Sum([SOMA EQUIPAMENTO]), type number},
        {"TOTAL GERAL", each List.Sum([TEMPO TOTAL]), type number},
        {"TOTAL GERAL SEM REPOUSO", each List.Sum([TEMPO TOTAL SEM REPOUSO]), type number}   // ★ NOVO
    }
),
 
    // ── reincorpora métodos que só tinham linhas Check ────────────────────────
    ComTodos =
        Table.ExpandTableColumn(
            Table.NestedJoin(
                TodosMetodos,
                {"Método e versão (DocNix)"},
                #"Linhas Agrupadas",
                {"Método e versão (DocNix)"},
                "Tot",
                JoinKind.LeftOuter
            ),
            "Tot",
            {"TOTAL SOMA BANCADA", "TOTAL SOMA EQUIPAMENTO", "TOTAL GERAL", "TOTAL GERAL SEM REPOUSO"},   // ★ NOVO
            {"TOTAL SOMA BANCADA", "TOTAL SOMA EQUIPAMENTO", "TOTAL GERAL", "TOTAL GERAL SEM REPOUSO"}    // ★ NOVO
        ),
 
    // ── marca os métodos Check ────────────────────────────────────────────────
    ComCheck =
        Table.AddColumn(ComTodos, "EhCheck",
            each List.Contains(MetodosCheck, [#"Método e versão (DocNix)"]),
            type logical),
 
    // ── zera os tempos dos métodos Check ──────────────────────────────────────
    Zerado =
        Table.ReplaceValue(
            ComCheck,
            each [EhCheck],
            each 0,
            (valorAtual, ehCheck, novo) => if ehCheck then novo else valorAtual,
            {"TOTAL SOMA BANCADA", "TOTAL SOMA EQUIPAMENTO", "TOTAL GERAL", "TOTAL GERAL SEM REPOUSO"}   // ★ NOVO
        ),
 
    // ── coluna sinalizadora Sim/Não ───────────────────────────────────────────
    ComFlag =
        Table.AddColumn(Zerado, "Check doc",
            each if [EhCheck] then "Sim" else "Não",
            type text),
 
    Final =
        Table.SelectColumns(
            ComFlag,
            {"Método e versão (DocNix)", "Descrição Metodo", "Check doc", "TOTAL SOMA BANCADA", "TOTAL SOMA EQUIPAMENTO", "TOTAL GERAL", "TOTAL GERAL SEM REPOUSO"}   // ★ NOVO
        ),
 
    TipoFinal =
        Table.TransformColumnTypes(
            Final,
            {{"TOTAL SOMA BANCADA", type number}, {"TOTAL SOMA EQUIPAMENTO", type number}, {"TOTAL GERAL", type number}, {"TOTAL GERAL SEM REPOUSO", type number}}   // ★ NOVO
        )
in
    TipoFinal
;

shared TC_COM_CAMPANHA = let

    // ── Fontes — carregadas uma única vez no início ───────────────────────────
    TC_Fonte          = BASE_TC_CAMP,
    Lotes_Camp        = FONTES_TC[Lotes_Camp],
    FamEquip          = FONTES_TC[FamEquip],
    Camp_Dedup_Global = FONTES_TC[Camp_Dedup],
    Skip_Dedup_Global = FONTES_TC[Skip_Dedup],
    TC_Orig_Global    = FONTES_TC[TC_Orig],

    // ── Função auxiliar: converte qualquer valor para número ──────────────────
    ToNum = (v as any) as number =>
        if v = null then 0
        else if v = "" then 0
        else if Value.Is(v, type number) then v
        else let n = try Number.From(v) otherwise 0 in n,

    // ── Função de cálculo de campanha ─────────────────────────────────────────
    CalcCamp = (tc as number, lotes as number, lotesXcamp as number,
                pct as number, numMeses as number) as number =>
        let
            nCamp     = Number.RoundUp(lotes / lotesXcamp, 0),
            campComp  = nCamp * tc,
            campResto = (lotes - nCamp) * tc * pct,
            tcMedio   = if lotes > 0
                        then (campComp + campResto) / lotes
                        else 0,
            resultado = if numMeses > 0
                        then tcMedio * lotes / numMeses
                        else 0
        in
            resultado,

    // ── Função de cálculo de skip ─────────────────────────────────────────────
    CalcSkip = (tc as number, lotes as number, nSkip as number,
                numMeses as number) as number =>
        let
            nSkip_Camp = if nSkip > 0
                         then Number.RoundUp(lotes / nSkip, 0)
                         else 0,
            resultado  = if numMeses > 0
                         then tc * nSkip_Camp / numMeses
                         else 0
        in
            resultado,

    // ── Colunas de identificação ──────────────────────────────────────────────
    ColsID = {"Método e versão (DocNix)", "FAM proposta",
              "Teste original", "PI"},

    // ── Colunas CRLQ/CRGS ────────────────────────────────────────────────────
    ColsNaTabela  = Table.ColumnNames(TC_Fonte),
    ColsEquipTags = List.Select(ColsNaTabela,
                       each Text.StartsWith(_, "CRLQ")
                         or Text.StartsWith(_, "CRGS")),

    // ── Grupos de etapas ──────────────────────────────────────────────────────
    EtapasBancada = {
        "1 - PREPARO (PADRÃO E SOLUÇÕES) - BANCADA",
        "2 - PREPARO AMOSTRA - BANCADA",
        "3 - ANÁLISE FQ - BANCADA",
        "6 - FINALIZAÇÃO DOS DADOS - BANCADA",
        "7 - CONFERÊNCIA DO PREPARO - BANCADA",
        "8 - TEMPO DO DISSOLUTOR - BANCADA"
    },
    EtapasEquip = {
        "9 - MONTAGEM DO EQUIPAMENTO - LEITURA",
        "10 - CONFERÊNCIA EQUIPAMENTO - LEITURA",
        "11 - TEMPO CONDICIONAMENTO - LEITURA",
        "12 - Nº INJEÇÕES PADRÃO - LEITURA",
        "12 - TEMPO PADRÃO (CORRIDA) - LEITURA",
        "13 - Nº INJEÇÕES AMOSTRA/ DILUENTE/ PLACEBO - LEITURA",
        "13 - TEMPO AMOSTRA/ DILUENTE/ PLACEBO (CORRIDA) - LEITURA",
        "14 - PROCESSAMENTO DA CORRIDA - LEITURA",
        "15 - CONFERÊNCIA PROCESSAMENTO DA CORRIDA",
        "16 - REVISÃO LAUDO - REVISÃO"
    },
    ColsEspectro = {"SPCT0071 - AA", "ICP", "SPCT - IV", "SPCT - UV"},
    EqNInj12     = "12 - Nº INJEÇÕES PADRÃO - LEITURA",
    EqTCor12     = "12 - TEMPO PADRÃO (CORRIDA) - LEITURA",
    EqNInj13     = "13 - Nº INJEÇÕES AMOSTRA/ DILUENTE/ PLACEBO - LEITURA",
    EqTCor13     = "13 - TEMPO AMOSTRA/ DILUENTE/ PLACEBO (CORRIDA) - LEITURA",

    // ── Colunas existentes por grupo ──────────────────────────────────────────
    ColsIDExist   = List.Intersect({ColsID, ColsNaTabela}),
    EtapasBExist  = List.Intersect({EtapasBancada, ColsNaTabela}),
    EtapasEExist  = List.Intersect({EtapasEquip, ColsNaTabela}),
    ColsEspExist  = List.Intersect({ColsEspectro, ColsNaTabela}),
    EqCols        = List.Intersect({
                        {EqNInj12,EqTCor12,EqNInj13,EqTCor13},
                        ColsNaTabela}),
    FlagsExist    = {"N_Camp","N_Skip","EhSkip"},

    // ── Bases limpas separadas ────────────────────────────────────────────────
    TC_Banc_Flag = Table.SelectRows(
                       Table.SelectColumns(TC_Fonte,
                           List.Distinct(
                               ColsIDExist & FlagsExist & EtapasBExist)),
                       each [#"Método e versão (DocNix)"] <> null),

    TC_Equip_Flag = Table.SelectRows(
                        Table.SelectColumns(TC_Fonte,
                            List.Intersect({
                                List.Distinct(
                                    ColsIDExist & FlagsExist & EtapasEExist),
                                ColsNaTabela})),
                        each [#"Método e versão (DocNix)"] <> null),

    TC_Esp_Flag  = if List.IsEmpty(ColsEspExist) then
                       #table(ColsIDExist & FlagsExist, {})
                   else
                       Table.SelectRows(
                           Table.SelectColumns(TC_Fonte,
                               List.Distinct(
                                   ColsIDExist & FlagsExist & ColsEspExist)),
                           each [#"Método e versão (DocNix)"] <> null),

    TC_EqTag_Flag = if List.IsEmpty(ColsEquipTags) or List.IsEmpty(EqCols) then
                        #table(ColsIDExist & FlagsExist, {})
                    else
                        Table.SelectRows(
                            Table.SelectColumns(TC_Fonte,
                                List.Distinct(
                                    ColsIDExist & FlagsExist
                                    & EqCols & ColsEquipTags)),
                            each [#"Método e versão (DocNix)"] <> null),

    // ── Funções auxiliares — usando fontes pré-carregadas ─────────────────────
    JoinDem = (tbl as table) =>
        let
            J = Table.NestedJoin(tbl,
                    {"Método e versão (DocNix)"}, DEMANDA_MPR,
                    {"MÉTODO DOCNIX"}, "Dem", JoinKind.LeftOuter),
            E = Table.ExpandTableColumn(J, "Dem",
                    {"Demanda_Total", "Demanda_MPR", "Num_Meses"},
                    {"Demanda_Total", "Demanda_MPR", "Num_Meses"})
        in
            E,

    JoinCamp = (tbl as table) =>
        let
            J = Table.NestedJoin(tbl,
                    {"Método e versão (DocNix)"},
                    Camp_Dedup_Global,
                    {"CÓD"}, "Camp2", JoinKind.LeftOuter),
            E = Table.ExpandTableColumn(J, "Camp2",
                    {"QTD LOTES CAMPANHA"}, {"LotePorCampanha"})
        in
            E,

    GetPct = (etapaKey as text) as any =>
        let r = Table.SelectRows(Lotes_Camp,
                    each [Etapa] = etapaKey & "_CAMPANHA")
        in if Table.RowCount(r) > 0
           then r{0}[#"% tempo"] else null,

    Pct_Et1  = GetPct("1 - PREPARO (PADRÃO E SOLUÇÕES) - BANCADA"),
    Pct_Et6  = GetPct("6 - FINALIZAÇÃO DOS DADOS - BANCADA"),
    Pct_Et7  = GetPct("7 - CONFERÊNCIA DO PREPARO - BANCADA"),
    Pct_Et9  = GetPct("9 - MONTAGEM DO EQUIPAMENTO - LEITURA"),
    Pct_Et10 = GetPct("10 - CONFERÊNCIA EQUIPAMENTO - LEITURA"),
    Pct_Et12 = GetPct("12 - TEMPO PADRÃO (CORRIDA) - LEITURA"),

    // ══════════════════════════════════════════════════════════════════════════
    // BLOCO A — MO BANCADA (etapas 1+2+3+6)
    // ══════════════════════════════════════════════════════════════════════════
    EtapasMOB = List.Intersect({
                    {"1 - PREPARO (PADRÃO E SOLUÇÕES) - BANCADA",
                     "2 - PREPARO AMOSTRA - BANCADA",
                     "3 - ANÁLISE FQ - BANCADA",
                     "6 - FINALIZAÇÃO DOS DADOS - BANCADA"},
                    ColsNaTabela}),

    MOB_Base  = Table.SelectColumns(TC_Banc_Flag,
                    ColsIDExist & FlagsExist & EtapasMOB),
    MOB_JoinD = JoinDem(MOB_Base),
    MOB_JoinC = JoinCamp(MOB_JoinD),

    MOB_CM = Table.AddColumn(MOB_JoinC, "CM_Min",
                 each
                   let
                       lotes      = ToNum([Demanda_Total]),
                       lotesXcamp = Number.RoundUp(ToNum([LotePorCampanha]), 0),
                       numMeses   = ToNum([Num_Meses]),
                       nSkip      = ToNum([N_Skip]),
                       ehSkip     = [EhSkip] = true,
                       nCamp      = if lotesXcamp > 0
                                    then Number.RoundUp(lotes / lotesXcamp, 0)
                                    else 0,
                       tc1 = ToNum(if List.Contains(EtapasMOB,
                                 "1 - PREPARO (PADRÃO E SOLUÇÕES) - BANCADA")
                             then Record.Field(_,
                                 "1 - PREPARO (PADRÃO E SOLUÇÕES) - BANCADA")
                             else null),
                       tc2 = ToNum(if List.Contains(EtapasMOB,
                                 "2 - PREPARO AMOSTRA - BANCADA")
                             then Record.Field(_,
                                 "2 - PREPARO AMOSTRA - BANCADA")
                             else null),
                       tc3 = ToNum(if List.Contains(EtapasMOB,
                                 "3 - ANÁLISE FQ - BANCADA")
                             then Record.Field(_,
                                 "3 - ANÁLISE FQ - BANCADA")
                             else null),
                       tc6 = ToNum(if List.Contains(EtapasMOB,
                                 "6 - FINALIZAÇÃO DOS DADOS - BANCADA")
                             then Record.Field(_,
                                 "6 - FINALIZAÇÃO DOS DADOS - BANCADA")
                             else null),
                       somaMOB = tc1 + tc2 + tc3 + tc6,
                       resultado =
                           if ehSkip then
                               CalcSkip(somaMOB, lotes, nSkip, numMeses)
                           else if nCamp = 0 then
                               if numMeses > 0
                               then somaMOB * lotes / numMeses
                               else 0
                           else if nCamp = 1 then
                               if numMeses > 0 and lotes > 0
                               then (somaMOB / lotes) * lotes / numMeses
                               else 0
                           else
                               let
                                   cm1 = if Pct_Et1 <> null then
                                             CalcCamp(tc1, lotes, lotesXcamp,
                                                      ToNum(Pct_Et1), numMeses)
                                         else if numMeses > 0 then
                                             tc1 * lotes / numMeses
                                         else 0,
                                   cm2 = if numMeses > 0
                                         then tc2 * lotes / numMeses
                                         else 0,
                                   cm3 = if numMeses > 0
                                         then tc3 * lotes / numMeses
                                         else 0,
                                   cm6 = if Pct_Et6 <> null then
                                             CalcCamp(tc6, lotes, lotesXcamp,
                                                      ToNum(Pct_Et6), numMeses)
                                         else if numMeses > 0 then
                                             tc6 * lotes / numMeses
                                         else 0
                               in
                                   cm1 + cm2 + cm3 + cm6
                   in
                       resultado,
                 type number),

    MOB_Grp   = Table.Group(MOB_CM,
                    {"Método e versão (DocNix)", "FAM proposta"}, {
                    {"CM_Min",      each List.Sum([CM_Min]),          type number},
                    {"Demanda_MPR", each List.Average([Demanda_MPR]), type number}}),
    MOB_Final = Table.AddColumn(
                    Table.TransformColumnTypes(MOB_Grp,
                        {{"FAM proposta", type text}}),
                    "PROCESSO", each "MO BANCADA", type text),

    // ══════════════════════════════════════════════════════════════════════════
    // BLOCO B — MO CONFERÊNCIA BANCADA e PI/TF (etapa 7)
    // ══════════════════════════════════════════════════════════════════════════
    CONF_Etapa  = "7 - CONFERÊNCIA DO PREPARO - BANCADA",
    CONF_Existe = List.Contains(ColsNaTabela, CONF_Etapa),

    CONF_Final =
        if not CONF_Existe then
            #table({"FAM proposta","PROCESSO","CM_Min","Demanda_MPR"}, {})
        else let
            B_Banc    = Table.SelectColumns(TC_Banc_Flag,
                            ColsIDExist & FlagsExist & {CONF_Etapa}),
            F_Banc    = Table.SelectRows(B_Banc,
                            each [#"FAM proposta"] <> "Fam PI/TF"
                              and ToNum(Record.Field(_, CONF_Etapa)) <> 0),
            JD_Banc   = JoinDem(F_Banc),
            JC_Banc   = JoinCamp(JD_Banc),
            CM_Banc   = Table.AddColumn(JC_Banc, "CM_Min",
                            each
                              let
                                  tc         = ToNum(Record.Field(_, CONF_Etapa)),
                                  lotes      = ToNum([Demanda_Total]),
                                  lotesXcamp = Number.RoundUp(
                                                   ToNum([LotePorCampanha]), 0),
                                  numMeses   = ToNum([Num_Meses]),
                                  nSkip      = ToNum([N_Skip]),
                                  ehSkip     = [EhSkip] = true,
                                  nCamp      = if lotesXcamp > 0
                                               then Number.RoundUp(
                                                        lotes / lotesXcamp, 0)
                                               else 0
                              in
                                  if ehSkip then
                                      CalcSkip(tc, lotes, nSkip, numMeses)
                                  else if nCamp = 0 then
                                      if numMeses > 0
                                      then tc * lotes / numMeses
                                      else 0
                                  else if nCamp = 1 then
                                      if numMeses > 0 and lotes > 0
                                      then (tc / lotes) * lotes / numMeses
                                      else 0
                                  else
                                      if Pct_Et7 <> null then
                                          CalcCamp(tc, lotes, lotesXcamp,
                                                   ToNum(Pct_Et7), numMeses)
                                      else if numMeses > 0 then
                                          tc * lotes / numMeses
                                      else 0,
                            type number),
            GRP_Banc  = Table.Group(CM_Banc,
                            {"Método e versão (DocNix)"}, {
                            {"CM_Min",      each List.Sum([CM_Min]),          type number},
                            {"Demanda_MPR", each List.Average([Demanda_MPR]), type number}}),
            FAM_Banc  = Table.AddColumn(GRP_Banc, "FAM proposta",
                            each "MO CONFERÊNCIA BANCADA", type text),
            PROC_Banc = Table.AddColumn(FAM_Banc, "PROCESSO",
                            each "MO CONFERÊNCIA BANCADA", type text),

            B_PITF    = Table.SelectColumns(TC_Banc_Flag,
                            ColsIDExist & FlagsExist & {CONF_Etapa}),
            F_PITF    = Table.SelectRows(B_PITF,
                            each [#"FAM proposta"] = "Fam PI/TF"
                              and ToNum(Record.Field(_, CONF_Etapa)) <> 0),
            JD_PITF   = JoinDem(F_PITF),
            JC_PITF   = JoinCamp(JD_PITF),
            CM_PITF   = Table.AddColumn(JC_PITF, "CM_Min",
                            each
                              let
                                  tc         = ToNum(Record.Field(_, CONF_Etapa)),
                                  lotes      = ToNum([Demanda_Total]),
                                  lotesXcamp = Number.RoundUp(
                                                   ToNum([LotePorCampanha]), 0),
                                  numMeses   = ToNum([Num_Meses]),
                                  nSkip      = ToNum([N_Skip]),
                                  ehSkip     = [EhSkip] = true,
                                  nCamp      = if lotesXcamp > 0
                                               then Number.RoundUp(
                                                        lotes / lotesXcamp, 0)
                                               else 0
                              in
                                  if ehSkip then
                                      CalcSkip(tc, lotes, nSkip, numMeses)
                                  else if nCamp = 0 then
                                      if numMeses > 0
                                      then tc * lotes / numMeses
                                      else 0
                                  else if nCamp = 1 then
                                      if numMeses > 0 and lotes > 0
                                      then (tc / lotes) * lotes / numMeses
                                      else 0
                                  else
                                      if Pct_Et7 <> null then
                                          CalcCamp(tc, lotes, lotesXcamp,
                                                   ToNum(Pct_Et7), numMeses)
                                      else if numMeses > 0 then
                                          tc * lotes / numMeses
                                      else 0,
                            type number),
            GRP_PITF  = Table.Group(CM_PITF,
                            {"Método e versão (DocNix)"}, {
                            {"CM_Min",      each List.Sum([CM_Min]),          type number},
                            {"Demanda_MPR", each List.Average([Demanda_MPR]), type number}}),
            FAM_PITF  = Table.AddColumn(GRP_PITF, "FAM proposta",
                            each "MO CONFERÊNCIA PI/TF", type text),
            PROC_PITF = Table.AddColumn(FAM_PITF, "PROCESSO",
                            each "MO CONFERÊNCIA PI/TF", type text)
        in
            Table.Combine({PROC_Banc, PROC_PITF}),

    // ══════════════════════════════════════════════════════════════════════════
    // BLOCO C — MO EQUIPAMENTO BANCADA (espectro)
    // ══════════════════════════════════════════════════════════════════════════
    ESPB_Final =
        if List.IsEmpty(ColsEspExist) then
            #table({"FAM proposta","PROCESSO","CM_Min","Demanda_MPR"}, {})
        else let
            B    = Table.AddColumn(TC_Esp_Flag, "TC_Unitario",
                       each
                           ToNum(if List.Contains(ColsEspExist, "SPCT0071 - AA")
                                 then Record.Field(_, "SPCT0071 - AA") else null)
                           +
                           ToNum(if List.Contains(ColsEspExist, "ICP")
                                 then Record.Field(_, "ICP") else null)
                           +
                           ToNum(if List.Contains(ColsEspExist, "SPCT - IV")
                                 then Record.Field(_, "SPCT - IV") else null)
                           +
                           ToNum(if List.Contains(ColsEspExist, "SPCT - UV")
                                 then Record.Field(_, "SPCT - UV") else null),
                       type number),
            F    = Table.SelectRows(B,
                       each [TC_Unitario] <> null and [TC_Unitario] <> 0),
            JD   = JoinDem(F),
            CM   = Table.AddColumn(JD, "CM_Min",
                       each
                         let
                             tc       = [TC_Unitario],
                             lotes    = ToNum([Demanda_Total]),
                             numMeses = ToNum([Num_Meses]),
                             nSkip    = ToNum([N_Skip]),
                             ehSkip   = [EhSkip] = true
                         in
                         if ehSkip then
                             CalcSkip(tc, lotes, nSkip, numMeses)
                         else if numMeses > 0
                         then tc * lotes / numMeses
                         else 0,
                       type number),
            GRP  = Table.Group(CM,
                       {"Método e versão (DocNix)"}, {
                       {"CM_Min",      each List.Sum([CM_Min]),          type number},
                       {"Demanda_MPR", each List.Average([Demanda_MPR]), type number}}),
            FAM  = Table.AddColumn(GRP, "FAM proposta",
                       each "MO EQUIPAMENTO BANCADA", type text),
            PROC = Table.AddColumn(FAM, "PROCESSO",
                       each "MO EQUIPAMENTO BANCADA", type text)
        in
            PROC,

    // ══════════════════════════════════════════════════════════════════════════
    // BLOCO D — MO EQUIPAMENTO (etapas 9+14)
    // ══════════════════════════════════════════════════════════════════════════
    Et9         = "9 - MONTAGEM DO EQUIPAMENTO - LEITURA",
    Et14        = "14 - PROCESSAMENTO DA CORRIDA - LEITURA",
    EtsMOEExist = List.Intersect({{Et9, Et14}, ColsNaTabela}),

    MOE_Final =
        if List.IsEmpty(EtsMOEExist) then
            #table({"FAM proposta","PROCESSO","CM_Min","Demanda_MPR"}, {})
        else let
            B    = Table.SelectColumns(TC_Equip_Flag,
                       ColsIDExist & FlagsExist & EtsMOEExist),
            UP   = Table.UnpivotOtherColumns(B,
                       ColsIDExist & FlagsExist,
                       "Etapa", "TC_Unitario"),
            F    = Table.SelectRows(UP,
                       each ToNum([TC_Unitario]) <> 0
                         and Text.From([TC_Unitario]) <> "S"),
            JD   = JoinDem(F),
            JC   = JoinCamp(JD),
            CM   = Table.AddColumn(JC, "CM_Min",
                       each
                         let
                             tc         = ToNum([TC_Unitario]),
                             lotes      = ToNum([Demanda_Total]),
                             lotesXcamp = Number.RoundUp(
                                              ToNum([LotePorCampanha]), 0),
                             numMeses   = ToNum([Num_Meses]),
                             nSkip      = ToNum([N_Skip]),
                             ehSkip     = [EhSkip] = true,
                             nCamp      = if lotesXcamp > 0
                                          then Number.RoundUp(
                                                   lotes / lotesXcamp, 0)
                                          else 0,
                             pct        = if [Etapa] = Et9
                                          then ToNum(Pct_Et9)
                                          else 0
                         in
                             if ehSkip then
                                 CalcSkip(tc, lotes, nSkip, numMeses)
                             else if nCamp = 0 then
                                 if numMeses > 0
                                 then tc * lotes / numMeses
                                 else 0
                             else if nCamp = 1 then
                                 if numMeses > 0 and lotes > 0
                                 then (tc / lotes) * lotes / numMeses
                                 else 0
                             else
                                 if pct > 0 then
                                     CalcCamp(tc, lotes, lotesXcamp,
                                              pct, numMeses)
                                 else if numMeses > 0 then
                                     tc * lotes / numMeses
                                 else 0,
                       type number),
            GRP  = Table.Group(CM,
                       {"Método e versão (DocNix)"}, {
                       {"CM_Min",      each List.Sum([CM_Min]),          type number},
                       {"Demanda_MPR", each List.Average([Demanda_MPR]), type number}}),
            FAM  = Table.AddColumn(GRP, "FAM proposta",
                       each "MO EQUIPAMENTO", type text),
            PROC = Table.AddColumn(FAM, "PROCESSO",
                       each "MO EQUIPAMENTO", type text)
        in
            PROC,

    // ══════════════════════════════════════════════════════════════════════════
    // BLOCO E — MO CONFERÊNCIA EQUIPAMENTO (etapas 10+15)
    // ══════════════════════════════════════════════════════════════════════════
    Et10          = "10 - CONFERÊNCIA EQUIPAMENTO - LEITURA",
    Et15          = "15 - CONFERÊNCIA PROCESSAMENTO DA CORRIDA",
    EtsCONFEExist = List.Intersect({{Et10, Et15}, ColsNaTabela}),

    CONFE_Final =
        if List.IsEmpty(EtsCONFEExist) then
            #table({"FAM proposta","PROCESSO","CM_Min","Demanda_MPR"}, {})
        else let
            B    = Table.SelectColumns(TC_Equip_Flag,
                       ColsIDExist & FlagsExist & EtsCONFEExist),
            UP   = Table.UnpivotOtherColumns(B,
                       ColsIDExist & FlagsExist,
                       "Etapa", "TC_Unitario"),
            F    = Table.SelectRows(UP,
                       each ToNum([TC_Unitario]) <> 0
                         and Text.From([TC_Unitario]) <> "S"),
            JD   = JoinDem(F),
            JC   = JoinCamp(JD),
            CM   = Table.AddColumn(JC, "CM_Min",
                       each
                         let
                             tc         = ToNum([TC_Unitario]),
                             lotes      = ToNum([Demanda_Total]),
                             lotesXcamp = Number.RoundUp(
                                              ToNum([LotePorCampanha]), 0),
                             numMeses   = ToNum([Num_Meses]),
                             nSkip      = ToNum([N_Skip]),
                             ehSkip     = [EhSkip] = true,
                             nCamp      = if lotesXcamp > 0
                                          then Number.RoundUp(
                                                   lotes / lotesXcamp, 0)
                                          else 0,
                             pct        = if [Etapa] = Et10
                                          then ToNum(Pct_Et10)
                                          else 0
                         in
                             if ehSkip then
                                 CalcSkip(tc, lotes, nSkip, numMeses)
                             else if nCamp = 0 then
                                 if numMeses > 0
                                 then tc * lotes / numMeses
                                 else 0
                             else if nCamp = 1 then
                                 if numMeses > 0 and lotes > 0
                                 then (tc / lotes) * lotes / numMeses
                                 else 0
                             else
                                 if pct > 0 then
                                     CalcCamp(tc, lotes, lotesXcamp,
                                              pct, numMeses)
                                 else if numMeses > 0 then
                                     tc * lotes / numMeses
                                 else 0,
                       type number),
            GRP  = Table.Group(CM,
                       {"Método e versão (DocNix)"}, {
                       {"CM_Min",      each List.Sum([CM_Min]),          type number},
                       {"Demanda_MPR", each List.Average([Demanda_MPR]), type number}}),
            FAM  = Table.AddColumn(GRP, "FAM proposta",
                       each "MO CONFERÊNCIA EQUIPAMENTO", type text),
            PROC = Table.AddColumn(FAM, "PROCESSO",
                       each "MO CONFERÊNCIA EQUIPAMENTO", type text)
        in
            PROC,

    // ══════════════════════════════════════════════════════════════════════════
    // BLOCO F — REVISÃO FINAL (etapa 16)
    // ══════════════════════════════════════════════════════════════════════════
    Et16 = "16 - REVISÃO LAUDO - REVISÃO",

    REV_Final =
        if not List.Contains(ColsNaTabela, Et16) then
            #table({"FAM proposta","PROCESSO","CM_Min","Demanda_MPR"}, {})
        else let
            B    = Table.SelectColumns(TC_Equip_Flag,
                       ColsIDExist & FlagsExist & {Et16}),
            F    = Table.SelectRows(B,
                       each ToNum(Record.Field(_, Et16)) <> 0),
            JD   = JoinDem(F),
            CM   = Table.AddColumn(JD, "CM_Min",
                       each
                         let
                             tc       = ToNum(Record.Field(_, Et16)),
                             lotes    = ToNum([Demanda_Total]),
                             numMeses = ToNum([Num_Meses]),
                             nSkip    = ToNum([N_Skip]),
                             ehSkip   = [EhSkip] = true
                         in
                         if ehSkip then
                             CalcSkip(tc, lotes, nSkip, numMeses)
                         else if numMeses > 0
                         then tc * lotes / numMeses
                         else 0,
                       type number),
            GRP  = Table.Group(CM,
                       {"Método e versão (DocNix)"}, {
                       {"CM_Min",      each List.Sum([CM_Min]),          type number},
                       {"Demanda_MPR", each List.Average([Demanda_MPR]), type number}}),
            FAM  = Table.AddColumn(GRP, "FAM proposta",
                       each "REVISÃO FINAL", type text),
            PROC = Table.AddColumn(FAM, "PROCESSO",
                       each "REVISÃO FINAL", type text)
        in
            PROC,

    // ══════════════════════════════════════════════════════════════════════════
    // BLOCO G — DISSOLUTOR (etapa 8)
    // ══════════════════════════════════════════════════════════════════════════
    Et8 = "8 - TEMPO DO DISSOLUTOR - BANCADA",

    DIS_Final =
        if not List.Contains(ColsNaTabela, Et8) then
            #table({"FAM proposta","PROCESSO","CM_Min","Demanda_MPR"}, {})
        else let
            B    = Table.SelectColumns(TC_Banc_Flag,
                       ColsIDExist & FlagsExist & {Et8}),
            F    = Table.SelectRows(B,
                       each ToNum(Record.Field(_, Et8)) <> 0),
            JD   = JoinDem(F),
            CM   = Table.AddColumn(JD, "CM_Min",
                       each
                         let
                             tc       = ToNum(Record.Field(_, Et8)),
                             lotes    = ToNum([Demanda_Total]),
                             numMeses = ToNum([Num_Meses]),
                             nSkip    = ToNum([N_Skip]),
                             ehSkip   = [EhSkip] = true
                         in
                         if ehSkip then
                             CalcSkip(tc, lotes, nSkip, numMeses)
                         else if numMeses > 0
                         then tc * lotes / numMeses
                         else 0,
                       type number),
            GRP  = Table.Group(CM,
                       {"Método e versão (DocNix)"}, {
                       {"CM_Min",      each List.Sum([CM_Min]),          type number},
                       {"Demanda_MPR", each List.Average([Demanda_MPR]), type number}}),
            FAM  = Table.AddColumn(GRP, "FAM proposta",
                       each "DISSOLUTOR", type text),
            PROC = Table.AddColumn(FAM, "PROCESSO",
                       each "DISSOLUTOR", type text)
        in
            PROC,

    // ══════════════════════════════════════════════════════════════════════════
    // BLOCO H — EQUIPAMENTO HPLC/CG
    // ══════════════════════════════════════════════════════════════════════════
    EQ_Final =
        if List.IsEmpty(EqCols) then
            #table({"FAM proposta","PROCESSO","CM_Min","Demanda_MPR"}, {})
        else let
            ColsOrig   = Table.ColumnNames(TC_Orig_Global),
            EqColsOrig = List.Intersect({EqCols, ColsOrig}),

            TC_Eq = Table.SelectRows(
                        Table.SelectColumns(TC_Orig_Global,
                            {"Método e versão (DocNix)",
                             "Equipamento Proposto",
                             "FAM proposta"} & EqColsOrig),
                        each let ep = [Equipamento Proposto]
                             in ep <> null and ep <> ""
                               and (Text.StartsWith(ep, "CRLQ")
                                 or Text.StartsWith(ep, "CRGS"))),

            JSkip = Table.NestedJoin(TC_Eq,
                        {"Método e versão (DocNix)"}, Skip_Dedup_Global,
                        {"MPR"}, "Skip", JoinKind.LeftOuter),
            ESkip = Table.ExpandTableColumn(JSkip, "Skip",
                        {"Qtde Lotes Skip"}, {"Qtde Lotes Skip"}),

            ComFlags = Table.AddColumn(
                           Table.AddColumn(ESkip,
                               "N_Skip",
                               each let v = [#"Qtde Lotes Skip"]
                                    in if v = null or v < 1 then 1 else v,
                               type number),
                               "EhSkip",
                               each [#"FAM proposta"] = "Impureza Skip Test"
                                 and [#"Qtde Lotes Skip"] <> null
                                 and [#"Qtde Lotes Skip"] >= 1,
                               type logical),

            // Buscar LotePorCampanha usando Camp_Dedup_Global
            JCamp = Table.NestedJoin(ComFlags,
                        {"Método e versão (DocNix)"}, Camp_Dedup_Global,
                        {"CÓD"}, "Camp3", JoinKind.LeftOuter),
            ECamp = Table.ExpandTableColumn(JCamp, "Camp3",
                        {"QTD LOTES CAMPANHA"}, {"LotePorCampanha"}),

            // Join com demanda direto — SEM usar JoinCamp para evitar duplicação
            JD = Table.ExpandTableColumn(
                     Table.NestedJoin(ECamp,
                         {"Método e versão (DocNix)"}, DEMANDA_MPR,
                         {"MÉTODO DOCNIX"}, "Dem", JoinKind.LeftOuter),
                     "Dem",
                     {"Demanda_Total", "Demanda_MPR", "Num_Meses"},
                     {"Demanda_Total", "Demanda_MPR", "Num_Meses"}),

            CM = Table.AddColumn(JD, "CM_Min",
                     each
                       let
                           nI12 = ToNum(if List.Contains(EqColsOrig, EqNInj12)
                                        then Record.Field(_, EqNInj12)
                                        else null),
                           tC12 = ToNum(if List.Contains(EqColsOrig, EqTCor12)
                                        then Record.Field(_, EqTCor12)
                                        else null),
                           tc12       = nI12 * tC12,
                           nI13 = ToNum(if List.Contains(EqColsOrig, EqNInj13)
                                        then Record.Field(_, EqNInj13)
                                        else null),
                           tC13 = ToNum(if List.Contains(EqColsOrig, EqTCor13)
                                        then Record.Field(_, EqTCor13)
                                        else null),
                           tc13       = nI13 * tC13,
                           somaEq     = tc12 + tc13,
                           lotes      = ToNum([Demanda_Total]),
                           lotesXcamp = Number.RoundUp(
                                            ToNum([LotePorCampanha]), 0),
                           numMeses   = ToNum([Num_Meses]),
                           nSkip      = ToNum([N_Skip]),
                           ehSkip     = [EhSkip] = true,
                           nCamp      = if lotesXcamp > 0
                                        then Number.RoundUp(
                                                 lotes / lotesXcamp, 0)
                                        else 0,
                           somaEqCamp =
                               if ehSkip then
                                   let nSkipCamp = if nSkip > 0
                                                   then Number.RoundUp(
                                                            lotes / nSkip, 0)
                                                   else 0
                                   in if lotes > 0
                                      then somaEq * nSkipCamp / lotes
                                      else 0
                               else if nCamp = 0 then somaEq
                               else if nCamp = 1 then
                                   if lotes > 0 then somaEq / lotes else 0
                               else
                                   let
                                       cc  = nCamp * tc12,
                                       cr  = (lotes - nCamp) * tc12
                                             * ToNum(Pct_Et12),
                                       t12 = if lotes > 0
                                             then (cc + cr) / lotes
                                             else 0
                                   in t12 + tc13,
                           resultado = if numMeses > 0
                                       then somaEqCamp * lotes / numMeses
                                       else 0
                       in
                           resultado,
                     type number),

            GRP  = Table.Group(CM,
                       {"Equipamento Proposto"}, {
                       {"CM_Min",      each List.Sum([CM_Min]),          type number},
                       {"Demanda_MPR", each List.Average([Demanda_MPR]), type number}}),
            PROC = Table.AddColumn(
                       Table.TransformColumnTypes(GRP,
                           {{"Equipamento Proposto", type text}}),
                       "PROCESSO",
                       each if Text.StartsWith([Equipamento Proposto], "CRLQ")
                            then "EQUIPAMENTO HPLC"
                            else if Text.StartsWith([Equipamento Proposto], "CRGS")
                            then "EQUIPAMENTO CG"
                            else "EQUIPAMENTO",
                       type text),
            REN  = Table.RenameColumns(PROC,
                       {{"Equipamento Proposto", "FAM proposta"}})
        in
            REN,

    // ══════════════════════════════════════════════════════════════════════════
    // COMBINAR TODOS OS BLOCOS
    // ══════════════════════════════════════════════════════════════════════════
    ColsSaida = {"FAM proposta", "PROCESSO", "CM_Min", "Demanda_MPR"},

    Padrao = (tbl as table) =>
        let
            Tipado      = Table.TransformColumnTypes(tbl, {
                              {"FAM proposta", type text},
                              {"PROCESSO",     type text},
                              {"CM_Min",       type number},
                              {"Demanda_MPR",  type number}}),
            Selecionado = Table.SelectColumns(Tipado, ColsSaida)
        in
            Selecionado,

    // ★ resultado guardado em memória: a CAP_PROPOSTA lê esta tabela mais de uma vez
    //   (antes os 8 blocos eram recalculados a cada leitura)
    Final = Table.Buffer(Table.Combine({
                Padrao(MOB_Final),
                Padrao(CONF_Final),
                Padrao(ESPB_Final),
                Padrao(MOE_Final),
                Padrao(CONFE_Final),
                Padrao(REV_Final),
                Padrao(DIS_Final),
                Padrao(EQ_Final)
            }))

in
    Final
;

shared Tabela_DemandaSemanal = //    Lê a base semanal indo direto à pasta MFV (antes o SharePoint.Files listava o site inteiro).
//    ★ Expurga os lotes cuja Previsão Meta cai DEPOIS do fim da semana da linha
//      (ex.: Semana Chave 202650 = 07/12 a 13/12 → sai tudo com Previsão Meta a partir de 14/12).
// ─────────────────────────────────────────────────────────────────────────────
 
let
    URLSite     = "https://hypermarcas.sharepoint.com/sites/ControledeQualidade-PA",
    Biblioteca  = "Documentos Compartilhados",
    Pasta       = "MFV",
    NomeArquivo = "Base Quarentena tratada.xlsx",
    NomeAba     = "Tbela_DemandaSemanal_futura",
 
    // ================== FUNÇÕES ==================
    // date / datetime / número / texto "dd/mm/aaaa" -> date ; texto livre (SEM PREVISÃO, NA...) -> null
    ParaData = (x as any) as nullable date =>
        if x = null then null
        else if x is date then x
        else if x is datetime then Date.From(x)
        else if x is number then Date.From(x)
        else try Date.FromText(Text.Trim(Text.From(x)), "pt-BR") otherwise null,
 
    // Semana Chave (ano + semana ISO, ex.: 20261 / 202650) -> domingo que fecha a semana
    FimDaSemana = (Chave as number) as date =>
        let
            Txt  = Text.From(Chave),
            Ano  = Number.FromText(Text.Start(Txt, 4)),
            Num  = Number.FromText(Text.Middle(Txt, 4)),
            Seg1 = Date.StartOfWeek(#date(Ano, 1, 4), Day.Monday)   // segunda da semana 1 (ISO)
        in
            Date.AddDays(Seg1, 7 * (Num - 1) + 6),
 
    // ★ OTIMIZADO: navega direto até a pasta MFV
    //   (o SharePoint.Files listava todos os arquivos do site antes de achar este)
    Site     = SharePoint.Contents(URLSite, [ApiVersion = 15]),
    Conteudo = Site{[Name = Biblioteca]}[Content]
                   {[Name = Pasta]}[Content]
                   {[Name = NomeArquivo]}[Content],
 
    Objetos = Excel.Workbook(Binary.Buffer(Conteudo), null, true),
 
    Filtrado =
        Table.SelectRows(
            Objetos,
            each [Kind] = "Sheet"
                 and Comparer.OrdinalIgnoreCase(Text.Trim([Item]), NomeAba) = 0
        ),
 
    Aba =
        if Table.IsEmpty(Filtrado)
        then error "Aba '" & NomeAba & "' não encontrada em " & NomeArquivo
        else Filtrado{0}[Data],
 
    Promovido = Table.PromoteHeaders(Aba, [PromoteAllScalars = true]),
 
    #"Linhas Válidas" =
        Table.SelectRows(
            Promovido,
            each [Cod] <> null and [Cod] <> "" and [#"Semana Chave"] <> null
        ),
 
    #"Tipo Alterado" =
        Table.TransformColumnTypes(
            #"Linhas Válidas",
            {{"Cod",             type text},
             {"Semana Chave",    Int64.Type},
             {"STATUS",          type text},
             {"Qtde de Lotes",   Int64.Type},
             {"MÉTODO DOCNIX",   type text},
             {"TC levantados?",  type text}}
        ),
 
    // ★ NOVO: Previsão Meta como data
    #"Previsão Meta Data" =
        Table.TransformColumns(
            #"Tipo Alterado",
            {{"Previsão Meta", ParaData, type nullable date}}
        ),
 
    // ★ NOVO: remove o que tem Previsão Meta depois do domingo da Semana Chave
    //   (sem Previsão Meta preenchida = fica na tabela)
    #"Meta Dentro da Semana" =
        Table.SelectRows(
            #"Previsão Meta Data",
            each [Previsão Meta] = null
                 or [Previsão Meta] <= FimDaSemana([Semana Chave])
        ),
 
    #"Status2 Adicionado" =
        Table.AddColumn(
            #"Meta Dentro da Semana",
            "Status2",
            each
                if [MÉTODO DOCNIX] = "Método não encontrado" then "Sem tempos"
                else if [MÉTODO DOCNIX] = null then "Sem tempos"
                else if [#"TC levantados?"] = "NÃO" then "Sem tempos"
                else "Tempos OK",
            type text
        ),
 
    #"Colunas Selecionadas" =
        Table.SelectColumns(#"Status2 Adicionado",{"Cod", "Semana Chave", "STATUS", "Qtde de Lotes", "Cluster Disp. Atual", "MÉTODO DOCNIX", "TC levantados?", "Status2", "Previsão Meta"})
in
    #"Colunas Selecionadas";

shared SRC_LOTES = let
    URLSite     = "https://hypermarcas.sharepoint.com/sites/ControledeQualidade-PA",
    Biblioteca  = "Documentos Compartilhados",
    Pasta       = "MFV",
    NomeArquivo = "Base Quarentena tratada.xlsx",
    NomeTabela  = "Lotes_Mes",

    Site     = SharePoint.Contents(URLSite, [ApiVersion = 15]),
    Conteudo = Site{[Name = Biblioteca]}[Content]
                   {[Name = Pasta]}[Content]
                   {[Name = NomeArquivo]}[Content],

    Objetos  = Excel.Workbook(Binary.Buffer(Conteudo), null, true),
    Tabela   = Objetos{[Item = NomeTabela, Kind = "Table"]}[Data],

    // ★ aceita variações do nome da coluna de código e padroniza como "Cod"
    Colunas  = Table.ColumnNames(Tabela),
    ColCod   = List.First(List.Select(Colunas, each
                   List.Contains({"COD", "CÓD", "CODIGO", "CÓDIGO"}, Text.Upper(Text.Trim(_)))), null),
    ComCod   = if ColCod = null
               then error Error.Record("Coluna de código não encontrada na Lotes_Mes",
                        "Colunas encontradas: " & Text.Combine(Colunas, " | "))
               else if ColCod = "Cod" then Tabela
               else Table.RenameColumns(Tabela, {{ColCod, "Cod"}}),

    Tipado   = Table.TransformColumnTypes(ComCod, {
                   {"Lote PA", type text}, {"Cod", type text}, {"Produto", type text},
                   {"Entrada CQ", type date}, {"Data DU", type date},
                   {"ORIGEM", type text}, {"SITUAÇÃO", type text}, {"STATUS ATUAL", type text}})
in
    Table.Buffer(Tipado);

shared SRC_DEM_SEMANAL = let
    // ★ lê a tabela semanal JÁ CARREGADA nesta pasta (aba Tabela_DemandaSemanal),
    //   em vez de baixar de novo o arquivo do SharePoint a cada atualização da CAP
    Fonte = Excel.CurrentWorkbook(){[Name="Tabela_DemandaSemanal"]}[Content],
    Sel   = Table.SelectColumns(Fonte,
                {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual"}),
    Tipos = Table.TransformColumnTypes(Sel, {
                {"Semana Chave", Int64.Type}, {"MÉTODO DOCNIX", type text}, {"Cod", type text},
                {"Qtde de Lotes", type number}, {"Cluster Disp. Atual", type text}})
in
    Table.Buffer(Tipos)
;

shared FAM_PROPOSTA = let
    Fonte = Excel.CurrentWorkbook(){[Name="Tabela_FAM"]}[Content],
    #"Tipo Alterado" = Table.TransformColumnTypes(Fonte,{
        {"PROCESSO", type text}, {"TURNOS", Int64.Type},
        {"QTDE 1° TURNO", type number}, {"QTDE 2° TURNO", type number},
        {"QTDE 3° TURNO", type number}, {"RECURSO MÉDIO ATUAL", type number},
        {"HRS TURNO", Int64.Type}, {"TOTAL RECURSO", type number}, {"OEE REAL", type number}})
in
    #"Tipo Alterado";

shared FILTRO_PERIODO = let
    Tabelas = Excel.CurrentWorkbook(),
    Tabela  = Tabelas{[Name="Tabela_FILTRO"]}[Content],

    // Sem "as text" no retorno — deixa o valor no tipo que vier da célula
    ObterValor = (nomeParametro as text) as any =>
        Table.SelectRows(Tabela, each [Parametro] = nomeParametro){0}[Valor],

    NivelDeVisao = Text.From(ObterValor("Nível de Visão")),
    MesInicio    = Text.From(ObterValor("Mês Início")),
    MesFim       = Text.From(ObterValor("Mês Fim")),
    SemanaChave  = Number.From(ObterValor("Semana (Chave)")),

    NomesColunas = {"Jan/2026","Fev/2026","Mar/2026","Abr/2026","Mai/2026","Jun/2026",
                    "Jul/2026","Ago/2026","Set/2026","Out/2026","Nov/2026","Dez/2026"},

    IdxInicio = List.PositionOf(NomesColunas, MesInicio),
    IdxFim    = List.PositionOf(NomesColunas, MesFim),

    MesesAtivos = List.Range(NomesColunas, IdxInicio, IdxFim - IdxInicio + 1),

    // ── Dias úteis do período (só o ramo do nível escolhido é calculado) ──────
    //   Semanal   -> Dias Úteis da semana escolhida (CALENDARIO_SEMANA)
    //   Mensal    -> Dias Úteis do mês (CALENDARIO_MES)
    //   Intervalo -> média dos Dias Úteis dos meses do intervalo
    DiasUteis =
        if NivelDeVisao = "Semanal" then
            let
                Cal    = Tabelas{[Name="CALENDARIO_SEMANA"]}[Content],
                Chaves = List.Transform(Cal[#"Semana Chave"], Number.From),
                Pos    = List.PositionOf(Chaves, SemanaChave)
            in
                if Pos < 0 then null else Number.From(Cal[#"Dias Úteis"]{Pos})
        else
            let
                Cal    = Tabelas{[Name="CALENDARIO_MES"]}[Content],
                AnoRef = Number.From(Text.AfterDelimiter(MesInicio, "/")),
                Sel    = Table.SelectRows(Cal, each
                             Number.From([Ano]) = AnoRef
                             and Number.From([#"Mês Nº"]) >= IdxInicio + 1
                             and Number.From([#"Mês Nº"]) <= IdxFim + 1),
                Dias   = List.RemoveNulls(List.Transform(Sel[#"Dias Úteis"], Number.From))
            in
                if List.IsEmpty(Dias) then null else List.Average(Dias),

    Resultado = [
        NivelDeVisao = NivelDeVisao,
        MesesAtivos  = MesesAtivos,
        SemanaChave  = SemanaChave,
        DiasUteis    = DiasUteis
    ]
in
    Resultado;

shared SRC_CAL_MES = let
    Fonte = Excel.CurrentWorkbook(){[Name = "CALENDARIO_MES"]}[Content]
in
    Fonte;

shared CAP_PROPOSTA = let

    // ── Fonte principal ───────────────────────────────────────────────────────
    Fonte = TC_COM_CAMPANHA,

    FonteTexto = Table.TransformColumnTypes(Fonte, {
                     {"FAM proposta", type text},
                     {"PROCESSO",     type text},
                     {"CM_Min",       type number},
                     {"Demanda_MPR",  type number}}),

    Agrupado = Table.Group(FonteTexto,
                   {"FAM proposta", "PROCESSO"}, {
                   {"CM_Min_Total", each List.Sum([CM_Min]),
                    type number}}),

    AgrupRen = Table.RenameColumns(Agrupado,
                   {{"PROCESSO", "PROCESSO_KEY"}}),

    // ── Tabelas pequenas de lookup, bufferizadas uma única vez ─────────────────
    FAM_PROPOSTA_Buf = Table.Buffer(FAM_PROPOSTA),

    Mesclado = Table.NestedJoin(AgrupRen,
                   {"FAM proposta", "PROCESSO_KEY"},
                   FAM_PROPOSTA_Buf,
                   {"FAMILIA", "PROCESSO"},
                   "Map", JoinKind.LeftOuter),
    Expandido = Table.ExpandTableColumn(Mesclado, "Map", {
                    "FAMILIA", "CLUSTER", "CATEGORIA",          // ★ CATEGORIA da Tabela_FAM
                    "RECURSO MÉDIO ATUAL",
                    "HRS TURNO",
                    "TOTAL RECURSO",
                    "OEE REAL"}),

    ComProcesso = Table.RenameColumns(Expandido,
                      {{"PROCESSO_KEY", "PROCESSO"}}),

    ComTipos = Table.TransformColumnTypes(ComProcesso, {
                   {"FAM proposta", type text},
                   {"PROCESSO",     type text},
                   {"FAMILIA",      type text},
                   {"CLUSTER",      type text},
                   {"CATEGORIA",    type text}}),

    ComFamilia = Table.AddColumn(ComTipos, "FAMILIA_FINAL",
                     each if [FAMILIA] <> null
                          then [FAMILIA]
                          else [#"FAM proposta"],
                     type text),

    ComMatch = Table.SelectRows(ComFamilia,
                   each [TOTAL RECURSO] <> null),
    SemMatch = Table.SelectRows(ComFamilia,
                   each [TOTAL RECURSO] = null),

    SemMatch_Join = Table.NestedJoin(SemMatch,
                        {"FAMILIA_FINAL"},
                        FAM_PROPOSTA_Buf,
                        {"FAMILIA"},
                        "Map2", JoinKind.LeftOuter),
    SemMatch_Exp  = Table.ExpandTableColumn(SemMatch_Join, "Map2", {
                        "CLUSTER",
                        "CATEGORIA",
                        "RECURSO MÉDIO ATUAL",
                        "HRS TURNO",
                        "TOTAL RECURSO",
                        "OEE REAL"},
                        {"CLUSTER_2",
                         "CATEGORIA_2",
                         "RECURSO MÉDIO ATUAL_2",
                         "HRS TURNO_2",
                         "TOTAL RECURSO_2",
                         "OEE REAL_2"}),

    SemMatch_Ren = Table.RenameColumns(SemMatch_Exp, {
                       {"CLUSTER",             "CLUSTER_OLD"},
                       {"CATEGORIA",           "CATEGORIA_OLD"},
                       {"RECURSO MÉDIO ATUAL", "RECURSO MÉDIO ATUAL_OLD"},
                       {"HRS TURNO",           "HRS TURNO_OLD"},
                       {"TOTAL RECURSO",       "TOTAL RECURSO_OLD"},
                       {"OEE REAL",            "OEE REAL_OLD"}}),

    SemMatch_ComRecord = Table.AddColumn(SemMatch_Ren, "Map3",
                              each [
                                  CLUSTER = [CLUSTER_2],
                                  CATEGORIA = [CATEGORIA_2],
                                  #"RECURSO MÉDIO ATUAL" = [#"RECURSO MÉDIO ATUAL_2"],
                                  #"HRS TURNO" = [#"HRS TURNO_2"],
                                  #"TOTAL RECURSO" = [#"TOTAL RECURSO_2"],
                                  #"OEE REAL" = [#"OEE REAL_2"]
                              ]),
    SemMatch_ExpRec = Table.ExpandRecordColumn(SemMatch_ComRecord, "Map3",
                              {"CLUSTER", "CATEGORIA", "RECURSO MÉDIO ATUAL", "HRS TURNO",
                               "TOTAL RECURSO", "OEE REAL"}),
    SemMatch_Final = Table.SelectColumns(SemMatch_ExpRec,
                          {"FAM proposta", "PROCESSO", "CM_Min_Total",
                           "FAMILIA_FINAL", "CLUSTER", "CATEGORIA",
                           "RECURSO MÉDIO ATUAL", "HRS TURNO",
                           "TOTAL RECURSO", "OEE REAL"}),

    ComMatch_Sel = Table.SelectColumns(ComMatch, {
                       "FAM proposta", "PROCESSO", "CM_Min_Total",
                       "FAMILIA_FINAL", "CLUSTER", "CATEGORIA",
                       "RECURSO MÉDIO ATUAL", "HRS TURNO",
                       "TOTAL RECURSO", "OEE REAL"}),

    Reunido = Table.Combine({ComMatch_Sel, SemMatch_Final}),

    ReunidoLimpo = Table.TransformColumnTypes(Reunido, {
                       {"FAM proposta",        type text},
                       {"PROCESSO",            type text},
                       {"FAMILIA_FINAL",       type text},
                       {"CLUSTER",             type text},
                       {"CATEGORIA",           type text},
                       {"CM_Min_Total",        type number},
                       {"RECURSO MÉDIO ATUAL", type number},
                       {"HRS TURNO",           type number},
                       {"TOTAL RECURSO",       type number},
                       {"OEE REAL",            type number}}),

    Filtrado = Table.SelectRows(ReunidoLimpo,
                   each [TOTAL RECURSO] <> null
                     and [TOTAL RECURSO] <> 0),

    // ── Métricas de capacidade ────────────────────────────────────────────────
    CM_HRS = Table.AddColumn(Filtrado, "CM (HRS)",
                 each [CM_Min_Total] / 60,
                 type number),

    OEE_NEC = Table.AddColumn(CM_HRS, "OEE NEC",
                  each if [TOTAL RECURSO] <> null and [TOTAL RECURSO] <> 0
                       then [#"CM (HRS)"] / [TOTAL RECURSO]
                       else null,
                  Percentage.Type),

    CARREG = Table.AddColumn(OEE_NEC, "CARREGAMENTO",
                 each if [OEE REAL] <> null and [OEE REAL] <> 0
                      then [OEE NEC] / [OEE REAL]
                      else null,
                 Percentage.Type),

    HC_NEC = Table.AddColumn(CARREG, "HC NECESSARIO",
                 each if [HRS TURNO] <> null and [HRS TURNO] <> 0
                       and [OEE REAL] <> null and [OEE REAL] <> 0
                      then [#"CM (HRS)"] / ([HRS TURNO] * [OEE REAL])
                      else null,
                 type number),

    // ── Demanda por família ───────────────────────────────────────────────────
    ColsBase       = Table.ColumnNames(BASE_TC_CAMP),
    TC_Orig_Global = FONTES_TC[TC_Orig],

    EqNInj12      = "12 - Nº INJEÇÕES PADRÃO - LEITURA",
    EqTCor12      = "12 - TEMPO PADRÃO (CORRIDA) - LEITURA",
    EqNInj13      = "13 - Nº INJEÇÕES AMOSTRA/ DILUENTE/ PLACEBO - LEITURA",
    EqTCor13      = "13 - TEMPO AMOSTRA/ DILUENTE/ PLACEBO (CORRIDA) - LEITURA",
    EqCols        = List.Intersect({
                        {EqNInj12, EqTCor12, EqNInj13, EqTCor13},
                        ColsBase}),

    // ── BASE_TC_CAMP + Demanda_MPR pré-unidos e bufferizados UMA VEZ ───────────
    // ★ DEMANDA_MPR guardada em memória uma única vez (agora com Demanda_Critica)
    DemBuf = Table.Buffer(DEMANDA_MPR),

    BaseTC_JoinDem = Table.NestedJoin(BASE_TC_CAMP,
                          {"Método e versão (DocNix)"}, DemBuf,
                          {"MÉTODO DOCNIX"}, "Dem", JoinKind.LeftOuter),
    BaseTC_ExpDem  = Table.ExpandTableColumn(BaseTC_JoinDem, "Dem",
                          {"Demanda_MPR", "Demanda_Critica"}, {"Demanda_MPR", "Demanda_Critica"}),
    BaseTC_ComDemanda = Table.Buffer(BaseTC_ExpDem),

    BaseDem_Fam = Table.Distinct(
                      Table.SelectColumns(BaseTC_ComDemanda,
                          {"Método e versão (DocNix)", "FAM proposta", "Demanda_MPR", "Demanda_Critica"}),
                      {"Método e versão (DocNix)", "FAM proposta"}),

    DemPorFam   = Table.SelectRows(
                      Table.Group(BaseDem_Fam,
                          {"FAM proposta"}, {
                          {"Demanda_Familia", each List.Sum([Demanda_MPR]),
                           type number},
                          {"Crit_Familia", each List.Sum([Demanda_Critica]),          // ★ lotes críticos
                           type number}}),
                      each [#"FAM proposta"] <> null
                        and [#"FAM proposta"] <> "Terceirizado"),

    // ── Funções auxiliares para demanda ─────────────────────────────────────────
    // ★ devolve a demanda (Dem) e os lotes críticos (Crit) dos mesmos métodos
    SomaDemMPR = (colunas as list) as record =>
        let
            ColsExist = List.Intersect({colunas, ColsBase}),
            Resultado =
                if List.IsEmpty(ColsExist) then [Dem = 0, Crit = null]
                else let
                    B    = Table.SelectColumns(BaseTC_ComDemanda,
                               {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica"} & ColsExist),
                    UP   = Table.UnpivotOtherColumns(B,
                               {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica"},
                               "Etapa", "TC_Val"),
                    F    = Table.SelectRows(UP,
                               each let v = [TC_Val]
                                    in v <> null and v <> 0 and v <> ""),
                    MPRs = Table.Distinct(
                               Table.SelectColumns(F,
                                   {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica"}),
                               {"Método e versão (DocNix)"})
                in
                    [Dem = List.Sum(MPRs[Demanda_MPR]), Crit = List.Sum(MPRs[Demanda_Critica])]
        in
            Resultado,

    SomaDemMPRFam = (coluna as text, filtroFam as text,
                     operador as text) as record =>
        let
            Existe = List.Contains(ColsBase, coluna),
            Resultado =
                if not Existe then [Dem = 0, Crit = null]
                else let
                    B    = Table.SelectColumns(BaseTC_ComDemanda,
                               {"Método e versão (DocNix)", "FAM proposta",
                                "Demanda_MPR", "Demanda_Critica", coluna}),
                    F    = Table.SelectRows(B,
                               each let v = Record.Field(_, coluna)
                                    in v <> null and v <> 0 and v <> ""),
                    FF   = if operador = "<>" then
                               Table.SelectRows(F,
                                   each [#"FAM proposta"] <> filtroFam)
                           else
                               Table.SelectRows(F,
                                   each [#"FAM proposta"] = filtroFam),
                    MPRs = Table.Distinct(
                               Table.SelectColumns(FF,
                                   {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica"}),
                               {"Método e versão (DocNix)"})
                in
                    [Dem = List.Sum(MPRs[Demanda_MPR]), Crit = List.Sum(MPRs[Demanda_Critica])]
        in
            Resultado,

    // ── Etapas para cálculo de demanda ────────────────────────────────────────
    CONF_Etapa = "7 - CONFERÊNCIA DO PREPARO - BANCADA",
    Et8        = "8 - TEMPO DO DISSOLUTOR - BANCADA",
    Et9        = "9 - MONTAGEM DO EQUIPAMENTO - LEITURA",
    Et10       = "10 - CONFERÊNCIA EQUIPAMENTO - LEITURA",
    Et14       = "14 - PROCESSAMENTO DA CORRIDA - LEITURA",
    Et15       = "15 - CONFERÊNCIA PROCESSAMENTO DA CORRIDA",
    Et16       = "16 - REVISÃO LAUDO - REVISÃO",
    ColsEsp    = {"SPCT0071 - AA", "ICP", "SPCT - IV", "SPCT - UV"},

    ConfRecs = {
                   {"MO CONFERÊNCIA BANCADA",     SomaDemMPRFam(CONF_Etapa, "Fam PI/TF", "<>")},
                   {"MO CONFERÊNCIA PI/TF",       SomaDemMPRFam(CONF_Etapa, "Fam PI/TF", "=")},
                   {"MO CONFERÊNCIA EQUIPAMENTO", SomaDemMPR({Et10, Et15})},
                   {"MO EQUIPAMENTO BANCADA",     SomaDemMPR(ColsEsp)},
                   {"REVISÃO FINAL",              SomaDemMPR({Et16})},
                   {"DISSOLUTOR",                 SomaDemMPR({Et8})},
                   {"MO EQUIPAMENTO",             SomaDemMPR({Et9, Et14})}
               },
    BaseDem_Conf = #table(
                       {"PROCESSO", "Demanda_Familia", "Crit_Familia"},
                       List.Transform(ConfRecs, each {_{0}, _{1}[Dem], _{1}[Crit]})),

    // ★ antes: 1 junção por equipamento (37 vezes); agora: 1 junção + 1 agrupamento, mesmo resultado
    // ★ filtra direto pelo prefixo (CRLQ/CRGS), sem procurar linha a linha numa lista
    ParesEquip  = Table.Distinct(
                      Table.SelectColumns(
                          Table.SelectRows(TC_Orig_Global, each
                              let e = [Equipamento Proposto]
                              in  e is text and e <> ""
                                  and (Text.StartsWith(e, "CRLQ") or Text.StartsWith(e, "CRGS"))),
                          {"Equipamento Proposto", "Método e versão (DocNix)"})),
    ParesDem    = Table.ExpandTableColumn(
                      Table.NestedJoin(ParesEquip,
                          {"Método e versão (DocNix)"}, DemBuf,
                          {"MÉTODO DOCNIX"}, "Dem", JoinKind.LeftOuter),
                      "Dem", {"Demanda_MPR", "Demanda_Critica"}, {"Demanda_MPR", "Demanda_Critica"}),
    EquipDemTab = Table.RenameColumns(
                      Table.Group(ParesDem, {"Equipamento Proposto"}, {
                          {"Demanda_Familia", each let s = List.Sum([Demanda_MPR]) in if s = null then 0 else s, type number},
                          {"Crit_Familia",    each List.Sum([Demanda_Critica]), type number}}),
                      {{"Equipamento Proposto", "FAM proposta"}}),

    // ── Join com demanda por família ──────────────────────────────────────────
    ComDemanda = Table.NestedJoin(HC_NEC,
                     {"FAM proposta"}, DemPorFam,
                     {"FAM proposta"}, "Dem",
                     JoinKind.LeftOuter),
    DemExp     = Table.ExpandTableColumn(ComDemanda, "Dem",
                     {"Demanda_Familia", "Crit_Familia"}, {"Soma Demanda Media", "Crit_Fam"}),

    ComDemConf = Table.NestedJoin(DemExp,
                     {"PROCESSO"}, BaseDem_Conf,
                     {"PROCESSO"}, "DemConf",
                     JoinKind.LeftOuter),
    DemConfExp = Table.ExpandTableColumn(ComDemConf, "DemConf",
                     {"Demanda_Familia", "Crit_Familia"}, {"Dem_Conf", "Crit_Conf"}),

    ComDemEquip = Table.NestedJoin(DemConfExp,
                      {"FAM proposta"}, EquipDemTab,
                      {"FAM proposta"}, "DemEquip",
                      JoinKind.LeftOuter),
    DemEquipExp = Table.ExpandTableColumn(ComDemEquip, "DemEquip",
                      {"Demanda_Familia", "Crit_Familia"}, {"Dem_Equip", "Crit_Equip"}),

    DemFinal = Table.AddColumn(DemEquipExp, "Soma Demanda Media Final",
                  each
                      let
                          T1 = try [Soma Demanda Media],
                          T2 = try [Dem_Conf],
                          T3 = try [Dem_Equip],
                          valor =
                              if not T1[HasError] and T1[Value] <> null then T1[Value]
                              else if not T2[HasError] and T2[Value] <> null then T2[Value]
                              else if not T3[HasError] and T3[Value] <> null then T3[Value]
                              else 0
                      in
                          valor,
                  type number),
    // ★ lotes críticos vindos da MESMA fonte usada na Soma Demanda Media
    CritFinal = Table.AddColumn(DemFinal, "Lotes Criticos",
                  each
                      let
                          T1 = try [Soma Demanda Media],
                          T2 = try [Dem_Conf],
                          T3 = try [Dem_Equip]
                      in
                          if not T1[HasError] and T1[Value] <> null then [Crit_Fam]
                          else if not T2[HasError] and T2[Value] <> null then [Crit_Conf]
                          else if not T3[HasError] and T3[Value] <> null then [Crit_Equip]
                          else null,
                  type number),
    DemFinalSel = Table.RemoveColumns(
                      Table.RenameColumns(CritFinal,
                          {{"Soma Demanda Media", "Soma Demanda Media Old"}}),
                      {"Soma Demanda Media Old", "Dem_Conf", "Dem_Equip", "Crit_Fam", "Crit_Conf", "Crit_Equip"}),
    DemFinalRen = Table.RenameColumns(DemFinalSel,
                      {{"Soma Demanda Media Final", "Soma Demanda Media"}}),

    // ── Dias úteis do período (calculado no FILTRO_DATA, lido via FILTRO_PERIODO) ──
    DiasUteisPeriodo = FILTRO_PERIODO[DiasUteis],

    // ── TAKT, TC MEDIO, FIFO ──────────────────────────────────────────────────
    TAKT = Table.AddColumn(DemFinalRen, "TAKT",
               each if [Soma Demanda Media] <> null
                     and [Soma Demanda Media] <> 0
                    then [TOTAL RECURSO] / [Soma Demanda Media]
                    else null,
               type number),

    TC_MED = Table.AddColumn(TAKT, "TC MEDIO",
                 each if [Soma Demanda Media] <> null
                       and [Soma Demanda Media] <> 0
                      then [#"CM (HRS)"] / [Soma Demanda Media]
                      else null,
               type number),

    FIFO = Table.AddColumn(TC_MED, "FIFO",
               each if [TAKT] <> null and [TAKT] <> 0
                     and DiasUteisPeriodo <> null and DiasUteisPeriodo <> 0
                    then [TOTAL RECURSO] / [TAKT] / DiasUteisPeriodo
                    else null,
               type number),

    // ★ % de lotes críticos (Crítico DDE + Crítico PV) sobre a Soma Demanda Media
    //   Só existe na visão Semanal; na Mensal fica em branco
    PctCrit = Table.AddColumn(FIFO, "% Críticos",
                  each if [Lotes Criticos] <> null
                        and [Soma Demanda Media] <> null and [Soma Demanda Media] <> 0
                       then [Lotes Criticos] / [Soma Demanda Media]
                       else null,
                  Percentage.Type),

    // ── Arredondar ────────────────────────────────────────────────────────────
    Arredondado = Table.TransformColumns(PctCrit, {
                      {"CM_Min_Total",        each if _ = null then null else Number.Round(_, 2), type number},
                      {"CM (HRS)",            each if _ = null then null else Number.Round(_, 2), type number},
                      {"RECURSO MÉDIO ATUAL", each if _ = null then null else Number.Round(_, 2), type number},
                      {"TOTAL RECURSO",       each if _ = null then null else Number.Round(_, 2), type number},
                      {"HC NECESSARIO",       each if _ = null then null else Number.Round(_, 2), type number},
                      {"Soma Demanda Media",  each if _ = null then null else Number.Round(_, 2), type number},
                      {"TAKT",               each if _ = null then null else Number.Round(_, 2), type number},
                      {"TC MEDIO",           each if _ = null then null else Number.Round(_, 2), type number},
                      {"FIFO",               each if _ = null then null else Number.Round(_, 2), type number},
                      {"% Críticos",         each if _ = null then null else Number.Round(_, 4), Percentage.Type}}),

    Renomeado  = Table.RenameColumns(Arredondado,
                     {{"FAMILIA_FINAL", "FAMILIA"}}),

    Reordenado = Table.ReorderColumns(
                     Table.SelectRows(Renomeado,
                         each [PROCESSO] <> null),
                     {"PROCESSO", "FAMILIA", "CLUSTER", "CATEGORIA",
                      "CM (HRS)", "RECURSO MÉDIO ATUAL",
                      "TOTAL RECURSO", "HRS TURNO",
                      "OEE REAL", "OEE NEC", "HC NECESSARIO",
                      "CARREGAMENTO", "Soma Demanda Media",
                      "TAKT", "TC MEDIO", "FIFO", "% Críticos"}),

    Final = Table.RemoveColumns(Reordenado,
                {"FAM proposta", "CM_Min_Total", "Lotes Criticos"}),

    Classificado = Table.Sort(Final,
                       {{"CLUSTER", Order.Ascending},
                        {"PROCESSO", Order.Ascending}})

in
    Classificado;

shared SRC_FERIADOS = let
    Fonte  = Excel.CurrentWorkbook(){[Name = "Tabela_FERIADOS"]}[Content],
    Tipado = Table.TransformColumnTypes(Fonte, {{"Data", type date}})
in
    Tipado;

shared HEIJUNKA_DADOS = let
    // ══ 1–2. Referência e dias úteis (CAL_HEIJUNKA = calendário oficial do mês) ══
    Cal        = CAL_HEIJUNKA,
    DataRef    = Cal[DataRef],
    IniMes     = Cal[IniMes],
    ColMes     = Cal[ColMes],
    UteisMes   = Cal[UteisMes],
    UteisDec   = Cal[UteisDec],
    UteisRest  = Cal[UteisRest],
    PesoSab    = Cal[PesoSab],

    // ══ 3. PLANEJADO: demanda do mês (Tabela_DEMANDA, CONSIDERAR? = SIM) ══════
    Dem        = Table.SelectRows(SRC_DEMANDA, each [#"CONSIDERAR?"] = "SIM"),
    DemMes     = Table.TransformColumns(
                     Table.SelectColumns(Dem, {"MÉTODO DOCNIX", ColMes}),
                     {{ColMes, each try Number.From(_) otherwise null, type nullable number}}),
    PlanoTotal = List.Sum(Table.Column(DemMes, ColMes)),
    PlanoMPR   = Table.Group(DemMes, {"MÉTODO DOCNIX"},
                     {{"Plano", each List.Sum(Table.Column(_, ColMes)), type nullable number}}),
    PlanoJoin  = Table.ExpandTableColumn(
                     Table.NestedJoin(PlanoMPR, {"MÉTODO DOCNIX"}, MAPA_LINHAS, {"MÉTODO DOCNIX"}, "L", JoinKind.Inner),
                     "L", {"LINHA"}),
    PlanoLinha = Table.Group(PlanoJoin, {"LINHA"}, {{"PLANO MÊS", each List.Sum([Plano]), type nullable number}}),
    PlanoTudo  = Table.Combine({PlanoLinha, #table({"LINHA", "PLANO MÊS"}, {{"TOTAL CQ", PlanoTotal}})}),

    // ══ 4. REALIZADO: lotes com DU real no mês, por linha e por dia ═══════════
    CodMetodo  = Table.Distinct(
                     Table.TransformColumns(
                         Table.SelectColumns(SRC_DEMANDA, {"CÓD", "MÉTODO DOCNIX"}),
                         {{"CÓD", each if _ = null then null else Text.From(_), type nullable text}}),
                     {"CÓD"}),
    MetodosMapa = List.Buffer(List.Distinct(MAPA_LINHAS[#"MÉTODO DOCNIX"])),

    Lib        = Table.SelectRows(SRC_LIBERADOS, each [Data DU] >= IniMes and [Data DU] <= DataRef),
    LibMet     = Table.ExpandTableColumn(
                     Table.NestedJoin(Lib, {"Cod"}, CodMetodo, {"CÓD"}, "M", JoinKind.LeftOuter),
                     "M", {"MÉTODO DOCNIX"}),
    LibDia     = Table.Buffer(Table.AddColumn(LibMet, "DIA",
                     each Text.PadStart(Text.From(Date.Day([Data DU])), 2, "0"), type text)),

    ContaLotes = (t as table) as table =>
                     Table.Group(t, {"DIA"}, {{"Lotes", each List.Count(List.Distinct([Lote PA])), Int64.Type}}),

    LibLinha   = Table.ExpandTableColumn(
                     Table.NestedJoin(LibDia, {"MÉTODO DOCNIX"}, MAPA_LINHAS, {"MÉTODO DOCNIX"}, "L", JoinKind.Inner),
                     "L", {"LINHA"}),
    RealLinha  = Table.Group(LibLinha, {"LINHA", "DIA"},
                     {{"Lotes", each List.Count(List.Distinct([Lote PA])), Int64.Type}}),
    RealTotal  = Table.AddColumn(ContaLotes(LibDia), "LINHA", each "TOTAL CQ", type text),
    SemMetodo  = Table.SelectRows(LibDia, each [#"MÉTODO DOCNIX"] = null
                                           or not List.Contains(MetodosMapa, [#"MÉTODO DOCNIX"])),
    RealSem    = Table.AddColumn(ContaLotes(SemMetodo), "LINHA", each "NÃO MAPEADO", type text),
    RealTudo   = Table.Combine({RealLinha, RealTotal, RealSem}),

    Dias       = List.Transform({1..31}, each Text.PadStart(Text.From(_), 2, "0")),
    Grade      = Table.Pivot(RealTudo, Dias, "DIA", "Lotes", List.Sum),

    // ══ 5. Junta plano + grade diária ═════════════════════════════════════════
    Linhas     = Table.Distinct(Table.Combine({
                     Table.SelectColumns(PlanoTudo, {"LINHA"}),
                     Table.SelectColumns(Grade, {"LINHA"})})),
    ComPlano   = Table.ExpandTableColumn(
                     Table.NestedJoin(Linhas, {"LINHA"}, PlanoTudo, {"LINHA"}, "P", JoinKind.LeftOuter),
                     "P", {"PLANO MÊS"}),
    ComGrade   = Table.ExpandTableColumn(
                     Table.NestedJoin(ComPlano, {"LINHA"}, Grade, {"LINHA"}, "G", JoinKind.LeftOuter),
                     "G", Dias),

    // cluster / categoria / processo da Tabela_FAM
    FamInfo    = Table.Distinct(Table.SelectColumns(FAM_PROPOSTA, {"FAMILIA", "PROCESSO", "CLUSTER", "CATEGORIA"}), {"FAMILIA"}),
    ComFam     = Table.ExpandTableColumn(
                     Table.NestedJoin(ComGrade, {"LINHA"}, FamInfo, {"FAMILIA"}, "F", JoinKind.LeftOuter),
                     "F", {"PROCESSO", "CLUSTER", "CATEGORIA"}),
    ComCluster = Table.AddColumn(ComFam, "CLUSTER_F", each
                     if [LINHA] = "TOTAL CQ" then "TOTAL"
                     else if [LINHA] = "NÃO MAPEADO" then "—"
                     else [CLUSTER], type text),

    // ══ 6. Indicadores do Heijunka ════════════════════════════════════════════
    ComRealAcum = Table.AddColumn(ComCluster, "REAL ACUM", each
                      let s = List.Sum(List.RemoveNulls(Record.FieldValues(Record.SelectFields(_, Dias))))
                      in if s = null then 0 else s, type number),
    ComRitmo    = Table.AddColumn(ComRealAcum, "RITMO PLANO (DIA)", each
                      if [PLANO MÊS] = null or UteisMes = 0 then null else [PLANO MÊS] / UteisMes, type nullable number),
    ComPlanoAc  = Table.AddColumn(ComRitmo, "PLANO ACUM", each
                      if [#"RITMO PLANO (DIA)"] = null then null else [#"RITMO PLANO (DIA)"] * UteisDec, type nullable number),
    ComAderen   = Table.AddColumn(ComPlanoAc, "ADERÊNCIA", each
                      if [PLANO ACUM] = null or [PLANO ACUM] = 0 then null else [REAL ACUM] / [PLANO ACUM], Percentage.Type),
    ComSaldo    = Table.AddColumn(ComAderen, "SALDO MÊS", each
                      if [PLANO MÊS] = null then null else [PLANO MÊS] - [REAL ACUM], type nullable number),
    ComNecess   = Table.AddColumn(ComSaldo, "RITMO NECESSÁRIO (DIA)", each
                      if [SALDO MÊS] = null or UteisRest <= 0.01 then null
                      else List.Max({[SALDO MÊS], 0}) / UteisRest, type nullable number),

    ComRef      = Table.AddColumn(
                      Table.AddColumn(
                          Table.AddColumn(
                              Table.AddColumn(ComNecess, "REALIZADO ATÉ", each DataRef, type date),
                              "DIAS ÚTEIS MÊS", each UteisMes, type number),
                          "DIAS ÚTEIS DECORRIDOS", each UteisDec, type number),
                      "PESO SÁBADO", each PesoSab, type number),

    // ══ 7. Ordem das linhas (mesma lógica da CAP) e arredondamento ════════════
    OrdemCluster = (c as nullable text) as number =>
        if c = null then 90
        else if c = "TOTAL" then 0
        else if c = "BANCADA" then 1
        else if Text.StartsWith(c, "CLUSTER ") then 10 + (try Number.From(Text.AfterDelimiter(c, " ")) otherwise 0)
        else if c = "EQUIPAMENTO" then 60
        else if c = "MO EQUIPAMENTO" then 61
        else if c = "REVISÃO FINAL" then 70
        else if c = "—" then 99
        else 80,
    ComOrdem    = Table.AddColumn(ComRef, "ORDEM", each OrdemCluster([CLUSTER_F]), Int64.Type),
    Ordenado    = Table.Sort(ComOrdem, {{"ORDEM", Order.Ascending}, {"PROCESSO", Order.Ascending},
                                        {"PLANO MÊS", Order.Descending}, {"LINHA", Order.Ascending}}),

    Final       = Table.SelectColumns(
                      Table.RenameColumns(
                          Table.RemoveColumns(Ordenado, {"CLUSTER"}),
                          {{"CLUSTER_F", "CLUSTER"}}),
                      {"CLUSTER", "CATEGORIA", "LINHA", "PLANO MÊS", "RITMO PLANO (DIA)", "PLANO ACUM",
                       "REAL ACUM", "ADERÊNCIA", "SALDO MÊS", "RITMO NECESSÁRIO (DIA)"}
                      & Dias & {"REALIZADO ATÉ", "DIAS ÚTEIS MÊS", "DIAS ÚTEIS DECORRIDOS", "PESO SÁBADO"}),

    Arredondado = Table.TransformColumns(Final, {
                      {"PLANO MÊS",              each if _ = null then null else Number.Round(_, 0), type nullable number},
                      {"RITMO PLANO (DIA)",      each if _ = null then null else Number.Round(_, 1), type nullable number},
                      {"PLANO ACUM",             each if _ = null then null else Number.Round(_, 0), type nullable number},
                      {"ADERÊNCIA",              each if _ = null then null else Number.Round(_, 4), Percentage.Type},
                      {"SALDO MÊS",              each if _ = null then null else Number.Round(_, 0), type nullable number},
                      {"RITMO NECESSÁRIO (DIA)", each if _ = null then null else Number.Round(_, 1), type nullable number},
                      {"DIAS ÚTEIS MÊS",         each Number.Round(_, 2), type number},
                      {"DIAS ÚTEIS DECORRIDOS",  each Number.Round(_, 2), type number},
                      {"PESO SÁBADO",            each Number.Round(_, 3), type number}})
in
    Arredondado;

shared HEIJUNKA_CODIGO = let
    // ══ 1. Referência e dias úteis (CAL_HEIJUNKA = mesmo calendário do HEIJUNKA) ══
    Cal      = CAL_HEIJUNKA,
    DataRef  = Cal[DataRef],
    ColMes   = Cal[ColMes],
    FracMes  = Cal[FracMes],

    // ══ 2. Plano por código (Tabela_DEMANDA; plano só com CONSIDERAR? = SIM) ═
    Catalogo = Table.Buffer(Table.Distinct(
                   Table.TransformColumns(
                       Table.SelectColumns(SRC_DEMANDA, {"CÓD", "DESCRIÇÃO", "MÉTODO DOCNIX", "CONSIDERAR?", ColMes}),
                       {{"CÓD",  each if _ = null then null else Text.Trim(Text.From(_)), type nullable text},
                        {ColMes, each try Number.From(_) otherwise null, type nullable number}}),
                   {"CÓD"})),
    ComPlano = Table.AddColumn(Catalogo, "PLANO MÊS", each
                   let v = Record.Field(_, ColMes)
                   in  if [#"CONSIDERAR?"] = "SIM" and v <> null then v else 0,
                   type number),

    // ══ 3. Lotes do mês por código (Lotes_Mes) ══════════════════════════════
    Lotes     = Table.Buffer(Table.TransformColumns(SRC_LOTES,
                    {{"Cod", each if _ = null or _ = "" then "(sem código)" else _, type text}})),
    DoMes     = Table.SelectRows(Lotes, each [ORIGEM] = "Entrada no mês"),
    PorCodMes = Table.Group(DoMes, {"Cod"}, {
        {"ENTRARAM",           each Table.RowCount(_), Int64.Type},
        {"LIBERADOS",          each Table.RowCount(Table.SelectRows(_, each [SITUAÇÃO] = "Liberado")), Int64.Type},
        {"EM ANDAMENTO",       each Table.RowCount(Table.SelectRows(_, each [SITUAÇÃO] = "Em andamento")), Int64.Type},
        {"SAÍRAM SEM DU",      each Table.RowCount(Table.SelectRows(_, each [SITUAÇÃO] = "Saiu sem DU")), Int64.Type},
        {"LOTES EM ANDAMENTO", each Text.Combine(List.Sort(Table.SelectRows(_, each [SITUAÇÃO] = "Em andamento")[Lote PA]), "; "), type text}}),
    Anteriores = Table.Group(
                     Table.SelectRows(Lotes, each [ORIGEM] <> "Entrada no mês" and [SITUAÇÃO] = "Liberado"),
                     {"Cod"}, {{"LIBERADOS MESES ANTERIORES", each Table.RowCount(_), Int64.Type}}),
    Produtos   = Table.Distinct(Table.SelectColumns(Lotes, {"Cod", "Produto"}), {"Cod"}),

    // ══ 4. Universo: códigos com plano no mês + códigos com lote no mês ══════
    CodPlano = Table.SelectColumns(Table.SelectRows(ComPlano, each [PLANO MÊS] > 0), {"CÓD"}),
    CodLotes = Table.RenameColumns(Table.Distinct(Table.SelectColumns(Lotes, {"Cod"})), {{"Cod", "CÓD"}}),
    Codigos  = Table.SelectRows(Table.Distinct(Table.Combine({CodPlano, CodLotes})), each [CÓD] <> null and [CÓD] <> ""),

    J1 = Table.ExpandTableColumn(Table.NestedJoin(Codigos, {"CÓD"}, ComPlano,   {"CÓD"}, "J", JoinKind.LeftOuter),
             "J", {"DESCRIÇÃO", "MÉTODO DOCNIX", "PLANO MÊS"}),
    J2 = Table.ExpandTableColumn(Table.NestedJoin(J1,      {"CÓD"}, PorCodMes,  {"Cod"}, "J", JoinKind.LeftOuter),
             "J", {"ENTRARAM", "LIBERADOS", "EM ANDAMENTO", "SAÍRAM SEM DU", "LOTES EM ANDAMENTO"}),
    J3 = Table.ExpandTableColumn(Table.NestedJoin(J2,      {"CÓD"}, Anteriores, {"Cod"}, "J", JoinKind.LeftOuter),
             "J", {"LIBERADOS MESES ANTERIORES"}),
    J4 = Table.ExpandTableColumn(Table.NestedJoin(J3,      {"CÓD"}, Produtos,   {"Cod"}, "J", JoinKind.LeftOuter),
             "J", {"Produto"}),

    Zero = (x) => if x = null then 0 else x,
    Base = Table.TransformColumns(J4, {
               {"PLANO MÊS",                  Zero, type number},
               {"ENTRARAM",                   Zero, Int64.Type},
               {"LIBERADOS",                  Zero, Int64.Type},
               {"EM ANDAMENTO",               Zero, Int64.Type},
               {"SAÍRAM SEM DU",              Zero, Int64.Type},
               {"LIBERADOS MESES ANTERIORES", Zero, Int64.Type}}),
    ComDesc = Table.AddColumn(Base, "DESCRIÇÃO PRODUTO", each
                  if [DESCRIÇÃO] <> null then Text.From([DESCRIÇÃO])
                  else if [Produto] <> null then Text.From([Produto]) else null,
                  type nullable text),

    // ══ 5. Código raiz: junta versões do mesmo produto (18557-0 e 18557-1) ═══
    ComRaiz  = Table.AddColumn(ComDesc, "CÓD RAIZ", each
                   if Text.Contains([CÓD], "-") then Text.BeforeDelimiter([CÓD], "-") else [CÓD], type text),

    // ══ 6. Cada versão em cada LINHA do Heijunka + TOTAL CQ ═════════════════
    //    (a linha vem do método de cada versão, igual ao HEIJUNKA_DADOS)
    Mapa     = Table.Buffer(MAPA_LINHAS),
    ComLinha = Table.ExpandTableColumn(
                   Table.NestedJoin(ComRaiz, {"MÉTODO DOCNIX"}, Mapa, {"MÉTODO DOCNIX"}, "L", JoinKind.LeftOuter),
                   "L", {"LINHA"}),
    LinhaOk  = Table.TransformColumns(ComLinha, {{"LINHA", each if _ = null then "NÃO MAPEADO" else _, type text}}),
    Total    = Table.AddColumn(ComRaiz, "LINHA", each "TOTAL CQ", type text),
    Tudo     = Table.Combine({Total, LinhaOk}),

    // ══ 7. Agrupa por LINHA + código raiz ═══════════════════════════════════
    PorRaiz = Table.Group(Tudo, {"LINHA", "CÓD RAIZ"}, {
        {"VERSÕES DO CÓDIGO", each Text.Combine(List.Sort(List.Distinct([CÓD])), "; "), type text},
        {"DESCRIÇÃO PRODUTO", each Table.Sort(_, {{"PLANO MÊS", Order.Descending}, {"ENTRARAM", Order.Descending}}){0}[DESCRIÇÃO PRODUTO], type nullable text},
        {"MÉTODO DOCNIX",     each Text.Combine(List.Distinct(List.RemoveNulls([MÉTODO DOCNIX])), "; "), type text},
        {"PLANO MÊS",         each List.Sum([PLANO MÊS]), type number},
        {"ENTRARAM",          each List.Sum([ENTRARAM]), Int64.Type},
        {"LIBERADOS",         each List.Sum([LIBERADOS]), Int64.Type},
        {"EM ANDAMENTO",      each List.Sum([EM ANDAMENTO]), Int64.Type},
        {"SAÍRAM SEM DU",     each List.Sum([SAÍRAM SEM DU]), Int64.Type},
        {"LIBERADOS MESES ANTERIORES", each List.Sum([LIBERADOS MESES ANTERIORES]), Int64.Type},
        {"LOTES EM ANDAMENTO", each Text.Combine(List.Select([LOTES EM ANDAMENTO], (x) => x <> null and x <> ""), "; "), type text}}),

    // ══ 8. Indicadores por código ═══════════════════════════════════════════
    C1 = Table.AddColumn(PorRaiz, "PLANO ATÉ HOJE", each [PLANO MÊS] * FracMes, type number),
    C2 = Table.AddColumn(C1, "NÃO CHEGOU", each List.Max({[PLANO MÊS] - [ENTRARAM], 0}), type number),
    C3 = Table.AddColumn(C2, "% DA DEMANDA LIBERADA", each
             if [PLANO MÊS] = 0 then null else [LIBERADOS] / [PLANO MÊS], Percentage.Type),
    C4 = Table.AddColumn(C3, "TOTAL LIBERADO NO MÊS", each [LIBERADOS] + [LIBERADOS MESES ANTERIORES], Int64.Type),
    C5 = Table.AddColumn(C4, "SITUAÇÃO", each
             let p = Number.Round([PLANO MÊS], 0, RoundingMode.AwayFromZero)
             in  if [PLANO MÊS] = 0 then (if [ENTRARAM] > 0 then "Fora do plano" else "Só meses anteriores")
                 else if [ENTRARAM] = 0 then "Não chegou"
                 else if [EM ANDAMENTO] > 0 then "Em andamento"
                 else if [LIBERADOS] = 0 then "Saiu sem DU"
                 else if [LIBERADOS] >= p then "Atendido"
                 else if [ENTRARAM] < p then "Liberado - aguarda chegada"
                 else "Saiu sem DU",
             type text),

    // ══ 9. Ordem: TOTAL CQ, linhas, NÃO MAPEADO; dentro da linha por situação ═
    OrdemSit = {"Em andamento", "Não chegou", "Liberado - aguarda chegada", "Saiu sem DU",
                "Atendido", "Fora do plano", "Só meses anteriores"},
    O1       = Table.AddColumn(C5, "_o1", each
                   if [LINHA] = "TOTAL CQ" then 0 else if [LINHA] = "NÃO MAPEADO" then 2 else 1, Int64.Type),
    O2       = Table.AddColumn(O1, "_o2", each List.PositionOf(OrdemSit, [SITUAÇÃO]), Int64.Type),
    Ordenado = Table.Sort(O2, {{"_o1", Order.Ascending}, {"LINHA", Order.Ascending},
                               {"_o2", Order.Ascending}, {"PLANO MÊS", Order.Descending}, {"CÓD RAIZ", Order.Ascending}}),
    ComRef   = Table.AddColumn(Ordenado, "REALIZADO ATÉ", each DataRef, type date),
    Renomear = Table.RenameColumns(ComRef, {{"CÓD RAIZ", "CÓD"}}),

    Final = Table.SelectColumns(Renomear, {
                "LINHA", "CÓD", "DESCRIÇÃO PRODUTO", "MÉTODO DOCNIX", "SITUAÇÃO",
                "PLANO MÊS", "PLANO ATÉ HOJE", "ENTRARAM", "NÃO CHEGOU",
                "LIBERADOS", "EM ANDAMENTO", "SAÍRAM SEM DU", "% DA DEMANDA LIBERADA",
                "LIBERADOS MESES ANTERIORES", "TOTAL LIBERADO NO MÊS",
                "LOTES EM ANDAMENTO", "VERSÕES DO CÓDIGO", "REALIZADO ATÉ"}),
    Arredondado = Table.TransformColumns(Final, {
                {"PLANO MÊS",      each Number.Round(_, 2), type number},
                {"PLANO ATÉ HOJE", each Number.Round(_, 1), type number},
                {"NÃO CHEGOU",     each Number.Round(_, 1), type number}})
in
    Arredondado
;

shared CAL_HEIJUNKA = let
    // ══ Referência (relativa): realizado até ONTEM, mês = mês de ontem ════════
    Hoje       = Date.From(DateTimeZone.RemoveZone(DateTimeZone.SwitchZone(DateTimeZone.UtcNow(), -3))),
    Ref        = Date.AddDays(Hoje, -1),
    Ini        = Date.StartOfMonth(Ref),
    Fim        = Date.EndOfMonth(Ref),
    MesesAbrev = {"Jan","Fev","Mar","Abr","Mai","Jun","Jul","Ago","Set","Out","Nov","Dez"},
    Col        = MesesAbrev{Date.Month(Ref) - 1} & "/" & Text.From(Date.Year(Ref)),

    // ══ Dias do mês: seg a sex = 1 dia; sábado = fração que fecha o CALENDARIO_MES ══
    Feriados   = List.Buffer(List.RemoveNulls(SRC_FERIADOS[Data])),
    DiasDoMes  = List.Dates(Ini, Duration.Days(Fim - Ini) + 1, #duration(1, 0, 0, 0)),
    Livre      = (d as date) as logical => not List.Contains(Feriados, d),
    EhSegSex   = (d as date) as logical => Date.DayOfWeek(d, Day.Monday) <= 4 and Livre(d),
    EhSabado   = (d as date) as logical => Date.DayOfWeek(d, Day.Monday) = 5 and Livre(d),
    NSegSex    = List.Count(List.Select(DiasDoMes, EhSegSex)),
    NSab       = List.Count(List.Select(DiasDoMes, EhSabado)),
    NSegSexDec = List.Count(List.Select(DiasDoMes, each _ <= Ref and EhSegSex(_))),
    NSabDec    = List.Count(List.Select(DiasDoMes, each _ <= Ref and EhSabado(_))),

    // dias úteis oficiais do mês (CALENDARIO_MES[Dias Úteis]) — ex.: Nov/2026 = 20,70
    CalMes     = Table.SelectRows(SRC_CAL_MES, each
                     Number.From([#"Mês Nº"]) = Date.Month(Ref) and Number.From([Ano]) = Date.Year(Ref)),
    UteisCal   = if Table.IsEmpty(CalMes) then null else Number.From(CalMes{0}[#"Dias Úteis"]),

    // peso do sábado = (dias úteis do calendário − seg a sex) ÷ sábados  → Nov/2026 = 0,426
    Peso       = if UteisCal = null or NSab = 0 then 1
                 else List.Max({0, List.Min({1, (UteisCal - NSegSex) / NSab})}),
    BaseMes    = NSegSex + Peso * NSab,
    BaseDec    = NSegSexDec + Peso * NSabDec,
    UMes       = if UteisCal = null then BaseMes else UteisCal,
    UDec       = if BaseMes = 0 then 0 else UMes * BaseDec / BaseMes,
    URest      = Number.Round(UMes - UDec, 6)
in
    [DataRef  = Ref,  IniMes   = Ini,  FimMes  = Fim,  ColMes = Col,
     UteisMes = UMes, UteisDec = UDec, UteisRest = URest,
     FracMes  = if UMes = 0 then 0 else UDec / UMes,
     PesoSab  = Peso];

shared HEIJUNKA_VISAO = let
    // ══ Base: plano x realizado do mês por linha (HEIJUNKA_DADOS) ════════════
    Dados    = Table.AddIndexColumn(HEIJUNKA_DADOS, "_ordem", 1, 1, Int64.Type),
    Ref      = List.Max(Dados[REALIZADO ATÉ]),
    DiasDec  = List.Max(Dados[DIAS ÚTEIS DECORRIDOS]),
    Dias     = List.Transform({1..31}, each Text.PadStart(Text.From(_), 2, "0")),

    // ══ ENTRADA por linha (soma da HEIJUNKA_CODIGO, já separada por LINHA) ═══
    Entrada  = Table.Group(HEIJUNKA_CODIGO, {"LINHA"}, {
                   {"ENTRADA ACUM",  each List.Sum([ENTRARAM]),     type number},
                   {"EM ANDAMENTO",  each List.Sum([EM ANDAMENTO]), type number}}),
    ComEnt   = Table.ExpandTableColumn(
                   Table.NestedJoin(Dados, {"LINHA"}, Entrada, {"LINHA"}, "E", JoinKind.LeftOuter),
                   "E", {"ENTRADA ACUM", "EM ANDAMENTO"}),
    EntZero  = Table.TransformColumns(ComEnt, {
                   {"ENTRADA ACUM", each if _ = null then 0 else _, type number},
                   {"EM ANDAMENTO", each if _ = null then 0 else _, type number}}),

    // ══ Horas do turno no MÊS de referência (CALENDARIO_MES), mesma regra da Tabela_FAM ══
    //    Mão de Obra -> MO - 1 / MO - 2 / MO - 3 / ADM ; Equipamento -> EQP - 1 / EQP - 2 / EQP - 3 / ADM2
    CalMes   = Table.SelectRows(SRC_CAL_MES, each
                   Number.From([#"Mês Nº"]) = Date.Month(Ref) and Number.From([Ano]) = Date.Year(Ref)),
    LinhaMes = if Table.IsEmpty(CalMes) then null else CalMes{0},
    HorasTurno = (categoria as nullable text, turnos as nullable number) as nullable number =>
        if LinhaMes = null or turnos = null or turnos < 1 or turnos > 4 then null
        else
            let
                Cols = if categoria = "Mão de Obra"
                       then {"MO - 1", "MO - 2", "MO - 3", "ADM"}
                       else {"EQP - 1", "EQP - 2", "EQP - 3", "ADM2"},
                v    = Record.FieldOrDefault(LinhaMes, Cols{Number.RoundDown(turnos) - 1}, null)
            in
                if v = null then null else Number.From(v),

    // ══ Dados gerais da Tabela_FAM (recurso médio e turnos) ═══════════════════
    Fam      = Table.Buffer(Table.Distinct(
                   Table.SelectColumns(FAM_PROPOSTA, {"FAMILIA", "CATEGORIA", "TURNOS", "RECURSO MÉDIO ATUAL"}),
                   {"FAMILIA"})),
    ComFam   = Table.ExpandTableColumn(
                   Table.NestedJoin(EntZero, {"LINHA"}, Fam, {"FAMILIA"}, "F", JoinKind.LeftOuter),
                   "F", {"TURNOS", "RECURSO MÉDIO ATUAL"}),

    // ══ DADOS GERAIS ══════════════════════════════════════════════════════════
    ComHoras = Table.AddColumn(ComFam, "Turno (Hrs) mês",
                   each HorasTurno([CATEGORIA], [TURNOS]), type nullable number),
    ComHxR   = Table.AddColumn(ComHoras, "Horas mês x recursos",
                   each if [RECURSO MÉDIO ATUAL] = null or [#"Turno (Hrs) mês"] = null then null
                        else [RECURSO MÉDIO ATUAL] * [#"Turno (Hrs) mês"], type nullable number),
    ComTakt  = Table.AddColumn(ComHxR, "TAKT (HR)",
                   each if [#"Horas mês x recursos"] = null or [PLANO MÊS] = null or [PLANO MÊS] = 0 then null
                        else [#"Horas mês x recursos"] / [PLANO MÊS], type nullable number),

    // ══ ENTRADA ═══════════════════════════════════════════════════════════════
    ComRitEnt = Table.AddColumn(ComTakt, "Ritmo lotes entrada (diário)",
                   each if DiasDec = null or DiasDec = 0 then null else [ENTRADA ACUM] / DiasDec, type nullable number),
    ComFarEnt = Table.AddColumn(ComRitEnt, "FAROL ENTRADA",
                   each if [PLANO ACUM] = null or [PLANO ACUM] = 0 then null else [ENTRADA ACUM] / [PLANO ACUM],
                   Percentage.Type),

    // ══ REALIZADO ═════════════════════════════════════════════════════════════
    ComRitReal = Table.AddColumn(ComFarEnt, "Ritmo lotes realizado (diário)",
                   each if DiasDec = null or DiasDec = 0 then null else [REAL ACUM] / DiasDec, type nullable number),

    Renomeado = Table.RenameColumns(ComRitReal, {
                    {"LINHA",                  "EQUIPE / EQUIPAMENTO"},
                    {"RECURSO MÉDIO ATUAL",    "Recurso / Turno"},
                    {"TURNOS",                 "Turnos"},
                    {"PLANO MÊS",              "Ritmo lotes planejado (mês)"},
                    {"RITMO PLANO (DIA)",      "Ritmo lotes planejado (diário)"},
                    {"PLANO ACUM",             "Ritmo lotes planejado (dias acumulado)"},
                    {"ENTRADA ACUM",           "Lotes entrada (dias acumulado)"},
                    {"EM ANDAMENTO",           "Lotes em andamento no CQ"},
                    {"REAL ACUM",              "Ritmo lotes realizado (dias acumulado)"},
                    {"ADERÊNCIA",              "FAROL RITMO REAL"},
                    {"RITMO NECESSÁRIO (DIA)", "Novo Ritmo (diário)"},
                    {"REALIZADO ATÉ",          "Realizado até"},
                    {"DIAS ÚTEIS MÊS",         "Dias úteis mês"},
                    {"DIAS ÚTEIS DECORRIDOS",  "Dias úteis decorridos"},
                    {"PESO SÁBADO",            "Peso sábado"}}),

    Ordenado  = Table.Sort(Renomeado, {{"_ordem", Order.Ascending}}),
    Final     = Table.SelectColumns(Ordenado,
                    {"EQUIPE / EQUIPAMENTO", "CLUSTER",
                     // DADOS GERAIS
                     "TAKT (HR)", "Recurso / Turno", "Turnos", "Turno (Hrs) mês", "Horas mês x recursos",
                     // PLANEJADO
                     "Ritmo lotes planejado (mês)", "Ritmo lotes planejado (diário)", "Ritmo lotes planejado (dias acumulado)",
                     // ENTRADA
                     "Lotes entrada (dias acumulado)", "Ritmo lotes entrada (diário)", "FAROL ENTRADA", "Lotes em andamento no CQ",
                     // REALIZADO
                     "Ritmo lotes realizado (diário)", "Ritmo lotes realizado (dias acumulado)", "FAROL RITMO REAL", "Novo Ritmo (diário)"}
                    & Dias & {"Realizado até", "Dias úteis mês", "Dias úteis decorridos", "Peso sábado"}),

    Arredondado = Table.TransformColumns(Final, {
                    {"TAKT (HR)",                      each if _ = null then null else Number.Round(_, 2), type nullable number},
                    {"Recurso / Turno",                each if _ = null then null else Number.Round(_, 2), type nullable number},
                    {"Turnos",                         each _, Int64.Type},
                    {"Turno (Hrs) mês",                each if _ = null then null else Number.Round(_, 1), type nullable number},
                    {"Horas mês x recursos",           each if _ = null then null else Number.Round(_, 1), type nullable number},
                    {"Ritmo lotes entrada (diário)",   each if _ = null then null else Number.Round(_, 1), type nullable number},
                    {"Ritmo lotes realizado (diário)", each if _ = null then null else Number.Round(_, 1), type nullable number}})
in
    Arredondado;