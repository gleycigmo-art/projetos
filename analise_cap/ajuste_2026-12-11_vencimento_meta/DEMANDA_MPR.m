let
    NivelDeVisao = FILTRO_PERIODO[NivelDeVisao],
 
    // Clusters considerados críticos (comparação sem diferenciar maiúsc./minúsc. e espaços)
    // ★ 11/12: AG também conta como crítico
    ClustersCriticos = {"CRÍTICO DDE", "CRÍTICO PV", "AG"},
 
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
            ComCritica  = Table.AddColumn(ComPeriodos, "Demanda_Critica", each null, type nullable number),
            // ★ vencimento da Previsão Meta só existe na base semanal
            ComVence    = Table.AddColumn(ComCritica, "Demanda_Vence", each null, type nullable number),
            ComVencido  = Table.AddColumn(ComVence, "Demanda_Vencido", each null, type nullable number)
        in
            ComVencido,
 
    // ===================== RAMO SEMANAL =====================
    ResultadoSemanal =
        let
            SemanaChave = FILTRO_PERIODO[SemanaChave],
            // ★ lê a tabela semanal já carregada na pasta (sem ir ao SharePoint)
            Colunas     = Table.SelectColumns(SRC_DEM_SEMANAL,
                              {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual", "Situação Meta"}),
            Filtrado    = Table.SelectRows(Colunas, each [#"Semana Chave"] = SemanaChave),
            // ★ lotes críticos da linha (Crítico DDE / Crítico PV / AG)
            ComCrit     = Table.AddColumn(Filtrado, "Qtde_Crit",
                              each let c = [#"Cluster Disp. Atual"]
                                   in if c <> null
                                         and List.Contains(ClustersCriticos, Text.Upper(Text.Trim(Text.From(c))))
                                      then [Qtde de Lotes] else 0,
                              type number),
            // ★ lotes que vencem na semana / já vencidos (coluna "Situação Meta" da Tabela_DemandaSemanal)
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
                               {"Demanda_Vencido", each List.Sum([Vencido_SKU]), type number}}),
            ComMedia    = Table.AddColumn(GrpMPR, "Demanda_MPR", each [Demanda_Total], type number),
            ComPeriodos = Table.AddColumn(ComMedia, "Num_Meses", each 1, type number)
        in
            ComPeriodos,
 
    // Resultado guardado em memória — TC_COM_CAMPANHA e CAP_PROPOSTA cruzam com esta tabela várias vezes
    Resultado = Table.Buffer(if NivelDeVisao = "Semanal" then ResultadoSemanal else ResultadoMensal)
in
    Resultado
