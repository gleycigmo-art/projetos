// ============================================================================
// CONSULTA: SRC_DEM_SEMANAL
// ============================================================================
let
    // ★ lê a tabela semanal JÁ CARREGADA nesta pasta (aba Tabela_DemandaSemanal),
    //   em vez de baixar de novo o arquivo do SharePoint a cada atualização da CAP
    Fonte = Excel.CurrentWorkbook(){[Name="Tabela_DemandaSemanal"]}[Content],
    // ★ "Vence LT na Semana": se a tabela ainda não tiver a coluna, ela vem vazia (sem erro)
    Sel   = Table.SelectColumns(Fonte,
                {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual",
                 "Vence LT na Semana"}, MissingField.UseNull),
    Tipos = Table.TransformColumnTypes(Sel, {
                {"Semana Chave", Int64.Type}, {"MÉTODO DOCNIX", type text}, {"Cod", type text},
                {"Qtde de Lotes", type number}, {"Cluster Disp. Atual", type text},
                {"Vence LT na Semana", type text}})
in
    Table.Buffer(Tipos)


// ============================================================================
// CONSULTA: DEMANDA_MPR
// ============================================================================
let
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
            ComCritica  = Table.AddColumn(ComPeriodos, "Demanda_Critica", each null, type nullable number),
            // ★ vencimento de lead time também só existe na base semanal
            ComVencLT   = Table.AddColumn(ComCritica, "Demanda_VencLT", each null, type nullable number)
        in
            ComVencLT,
 
    // ===================== RAMO SEMANAL =====================
    ResultadoSemanal =
        let
            SemanaChave = FILTRO_PERIODO[SemanaChave],
            // ★ lê a tabela semanal já carregada na pasta (sem ir ao SharePoint)
            Colunas     = Table.SelectColumns(SRC_DEM_SEMANAL,
                              {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual",
                               "Vence LT na Semana"}),
            Filtrado    = Table.SelectRows(Colunas, each [#"Semana Chave"] = SemanaChave),
            // ★ lotes críticos da linha (Crítico DDE / Crítico PV)
            ComCrit     = Table.AddColumn(Filtrado, "Qtde_Crit",
                              each let c = [#"Cluster Disp. Atual"]
                                   in if c <> null
                                         and List.Contains(ClustersCriticos, Text.Upper(Text.Trim(Text.From(c))))
                                      then [Qtde de Lotes] else 0,
                              type number),
            // ★ lotes cujo lead time (Previsão Meta) vence na semana escolhida
            ComVenc     = Table.AddColumn(ComCrit, "Qtde_VencLT",
                              each if [#"Vence LT na Semana"] = "SIM" then [Qtde de Lotes] else 0,
                              type number),
            GrpSKU      = Table.Group(ComVenc, {"MÉTODO DOCNIX", "Cod"},
                              {{"Qtde_SKU",  each List.Sum([Qtde de Lotes]), type number},
                               {"Crit_SKU",  each List.Sum([Qtde_Crit]),     type number},
                               {"Venc_SKU",  each List.Sum([Qtde_VencLT]),   type number}}),
            GrpMPR      = Table.Group(GrpSKU, {"MÉTODO DOCNIX"},
                              {{"Demanda_Total",   each List.Sum([Qtde_SKU]), type number},
                               {"Demanda_Critica", each List.Sum([Crit_SKU]), type number},
                               {"Demanda_VencLT",  each List.Sum([Venc_SKU]), type number}}),
            ComMedia    = Table.AddColumn(GrpMPR, "Demanda_MPR", each [Demanda_Total], type number),
            ComPeriodos = Table.AddColumn(ComMedia, "Num_Meses", each 1, type number)
        in
            ComPeriodos,
 
    // Resultado guardado em memória — TC_COM_CAMPANHA e CAP_PROPOSTA cruzam com esta tabela várias vezes
    Resultado = Table.Buffer(if NivelDeVisao = "Semanal" then ResultadoSemanal else ResultadoMensal)
in
    Resultado


// ============================================================================
// CONSULTA: CAP_PROPOSTA
// ============================================================================
let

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
                          {"Demanda_MPR", "Demanda_Critica", "Demanda_VencLT"}, {"Demanda_MPR", "Demanda_Critica", "Demanda_VencLT"}),
    BaseTC_ComDemanda = Table.Buffer(BaseTC_ExpDem),

    BaseDem_Fam = Table.Distinct(
                      Table.SelectColumns(BaseTC_ComDemanda,
                          {"Método e versão (DocNix)", "FAM proposta", "Demanda_MPR", "Demanda_Critica", "Demanda_VencLT"}),
                      {"Método e versão (DocNix)", "FAM proposta"}),

    DemPorFam   = Table.SelectRows(
                      Table.Group(BaseDem_Fam,
                          {"FAM proposta"}, {
                          {"Demanda_Familia", each List.Sum([Demanda_MPR]),
                           type number},
                          {"Crit_Familia", each List.Sum([Demanda_Critica]),          // ★ lotes críticos
                           type number},
                          {"Venc_Familia", each List.Sum([Demanda_VencLT]),           // ★ lotes com LT vencendo na semana
                           type number}}),
                      each [#"FAM proposta"] <> null
                        and [#"FAM proposta"] <> "Terceirizado"),

    // ── Funções auxiliares para demanda ─────────────────────────────────────────
    // ★ devolve a demanda (Dem) e os lotes críticos (Crit) dos mesmos métodos
    SomaDemMPR = (colunas as list) as record =>
        let
            ColsExist = List.Intersect({colunas, ColsBase}),
            Resultado =
                if List.IsEmpty(ColsExist) then [Dem = 0, Crit = null, Venc = null]
                else let
                    B    = Table.SelectColumns(BaseTC_ComDemanda,
                               {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica", "Demanda_VencLT"} & ColsExist),
                    UP   = Table.UnpivotOtherColumns(B,
                               {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica", "Demanda_VencLT"},
                               "Etapa", "TC_Val"),
                    F    = Table.SelectRows(UP,
                               each let v = [TC_Val]
                                    in v <> null and v <> 0 and v <> ""),
                    MPRs = Table.Distinct(
                               Table.SelectColumns(F,
                                   {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica", "Demanda_VencLT"}),
                               {"Método e versão (DocNix)"})
                in
                    [Dem = List.Sum(MPRs[Demanda_MPR]), Crit = List.Sum(MPRs[Demanda_Critica]),
                     Venc = List.Sum(MPRs[Demanda_VencLT])]
        in
            Resultado,

    SomaDemMPRFam = (coluna as text, filtroFam as text,
                     operador as text) as record =>
        let
            Existe = List.Contains(ColsBase, coluna),
            Resultado =
                if not Existe then [Dem = 0, Crit = null, Venc = null]
                else let
                    B    = Table.SelectColumns(BaseTC_ComDemanda,
                               {"Método e versão (DocNix)", "FAM proposta",
                                "Demanda_MPR", "Demanda_Critica", "Demanda_VencLT", coluna}),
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
                                   {"Método e versão (DocNix)", "Demanda_MPR", "Demanda_Critica", "Demanda_VencLT"}),
                               {"Método e versão (DocNix)"})
                in
                    [Dem = List.Sum(MPRs[Demanda_MPR]), Crit = List.Sum(MPRs[Demanda_Critica]),
                     Venc = List.Sum(MPRs[Demanda_VencLT])]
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
                       {"PROCESSO", "Demanda_Familia", "Crit_Familia", "Venc_Familia"},
                       List.Transform(ConfRecs, each {_{0}, _{1}[Dem], _{1}[Crit], _{1}[Venc]})),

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
                      "Dem", {"Demanda_MPR", "Demanda_Critica", "Demanda_VencLT"}, {"Demanda_MPR", "Demanda_Critica", "Demanda_VencLT"}),
    EquipDemTab = Table.RenameColumns(
                      Table.Group(ParesDem, {"Equipamento Proposto"}, {
                          {"Demanda_Familia", each let s = List.Sum([Demanda_MPR]) in if s = null then 0 else s, type number},
                          {"Crit_Familia",    each List.Sum([Demanda_Critica]), type number},
                          {"Venc_Familia",    each List.Sum([Demanda_VencLT]),  type number}}),
                      {{"Equipamento Proposto", "FAM proposta"}}),

    // ── Join com demanda por família ──────────────────────────────────────────
    ComDemanda = Table.NestedJoin(HC_NEC,
                     {"FAM proposta"}, DemPorFam,
                     {"FAM proposta"}, "Dem",
                     JoinKind.LeftOuter),
    DemExp     = Table.ExpandTableColumn(ComDemanda, "Dem",
                     {"Demanda_Familia", "Crit_Familia", "Venc_Familia"}, {"Soma Demanda Media", "Crit_Fam", "Venc_Fam"}),

    ComDemConf = Table.NestedJoin(DemExp,
                     {"PROCESSO"}, BaseDem_Conf,
                     {"PROCESSO"}, "DemConf",
                     JoinKind.LeftOuter),
    DemConfExp = Table.ExpandTableColumn(ComDemConf, "DemConf",
                     {"Demanda_Familia", "Crit_Familia", "Venc_Familia"}, {"Dem_Conf", "Crit_Conf", "Venc_Conf"}),

    ComDemEquip = Table.NestedJoin(DemConfExp,
                      {"FAM proposta"}, EquipDemTab,
                      {"FAM proposta"}, "DemEquip",
                      JoinKind.LeftOuter),
    DemEquipExp = Table.ExpandTableColumn(ComDemEquip, "DemEquip",
                      {"Demanda_Familia", "Crit_Familia", "Venc_Familia"}, {"Dem_Equip", "Crit_Equip", "Venc_Equip"}),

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
    // ★ lotes com lead time vencendo na semana, da MESMA fonte usada na Soma Demanda Media
    VencFinal = Table.AddColumn(CritFinal, "Lotes Venc. LT",
                  each
                      let
                          T1 = try [Soma Demanda Media],
                          T2 = try [Dem_Conf],
                          T3 = try [Dem_Equip]
                      in
                          if not T1[HasError] and T1[Value] <> null then [Venc_Fam]
                          else if not T2[HasError] and T2[Value] <> null then [Venc_Conf]
                          else if not T3[HasError] and T3[Value] <> null then [Venc_Equip]
                          else null,
                  type number),
    DemFinalSel = Table.RemoveColumns(
                      Table.RenameColumns(VencFinal,
                          {{"Soma Demanda Media", "Soma Demanda Media Old"}}),
                      {"Soma Demanda Media Old", "Dem_Conf", "Dem_Equip", "Crit_Fam", "Crit_Conf", "Crit_Equip",
                       "Venc_Fam", "Venc_Conf", "Venc_Equip"}),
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

    // ★ % de lotes cujo lead time (Previsão Meta) vence na semana, sobre a Soma Demanda Media
    //   Só existe na visão Semanal; na Mensal fica em branco
    PctVenc = Table.AddColumn(PctCrit, "% Venc. LT",
                  each if [#"Lotes Venc. LT"] <> null
                        and [Soma Demanda Media] <> null and [Soma Demanda Media] <> 0
                       then [#"Lotes Venc. LT"] / [Soma Demanda Media]
                       else null,
                  Percentage.Type),

    // ── Arredondar ────────────────────────────────────────────────────────────
    Arredondado = Table.TransformColumns(PctVenc, {
                      {"CM_Min_Total",        each if _ = null then null else Number.Round(_, 2), type number},
                      {"CM (HRS)",            each if _ = null then null else Number.Round(_, 2), type number},
                      {"RECURSO MÉDIO ATUAL", each if _ = null then null else Number.Round(_, 2), type number},
                      {"TOTAL RECURSO",       each if _ = null then null else Number.Round(_, 2), type number},
                      {"HC NECESSARIO",       each if _ = null then null else Number.Round(_, 2), type number},
                      {"Soma Demanda Media",  each if _ = null then null else Number.Round(_, 2), type number},
                      {"TAKT",               each if _ = null then null else Number.Round(_, 2), type number},
                      {"TC MEDIO",           each if _ = null then null else Number.Round(_, 2), type number},
                      {"FIFO",               each if _ = null then null else Number.Round(_, 2), type number},
                      {"% Críticos",         each if _ = null then null else Number.Round(_, 4), Percentage.Type},
                      {"Lotes Venc. LT",     each if _ = null then null else Number.Round(_, 2), type number},
                      {"% Venc. LT",         each if _ = null then null else Number.Round(_, 4), Percentage.Type}}),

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
                      "TAKT", "TC MEDIO", "FIFO", "% Críticos", "Lotes Venc. LT", "% Venc. LT"}),

    Final = Table.RemoveColumns(Reordenado,
                {"FAM proposta", "CM_Min_Total", "Lotes Criticos"}),

    Classificado = Table.Sort(Final,
                       {{"CLUSTER", Order.Ascending},
                        {"PROCESSO", Order.Ascending}})

in
    Classificado
