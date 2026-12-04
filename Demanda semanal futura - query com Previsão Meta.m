let
    // ================== PARÂMETROS ==================
    CaminhoArquivo      = "G:\Controle de Qualidade - Equipe Suporte\Indicador\2. Indicadores PA\Empilhado Quarentena.xlsx",
    NomeAba             = "Quarentena CQ",
    QtdSemanasHistorico = 8,    // últimas 8 semanas + próxima semana

    // Data de referência RELATIVA = hoje (Brasília). Para simular outra data: #date(2026, 10, 9)
    DataBase = Date.From(DateTimeZone.RemoveZone(DateTimeZone.SwitchZone(DateTimeZone.UtcNow(), -3))),

    StatusExcluir = List.Buffer({
        "ANÁLISE EXTERNA", "INVESTIGAÇÃO F1B", "RO COM GQ", "AG. MICRO",
        "AG. ENTRADA 8000", "AG. REGULARIZAÇÃO", "AG. REVISÃO",
        "AG. EMBALAGEM FINAL", "AG. DU", "DU APROVADO", "DU REPROVADO"
    }),
    FamiliasExcluir = List.Buffer({"COSMED GYN", "COSMED P37"}),

    ColunasUsadas = {
        "Cod", "Lote PA", "STATUS", "FAM.", "Cluster Disp. Atual",
        "Previsão Micro", "Previsão DU", "DATA DU REAL", "DATA RELATÓRIO","Previsão Meta"
    },

    // ================== FUNÇÕES ==================
    // date / datetime / texto "dd/mm/aaaa" -> date ; texto livre (AG AMOSTRA, NA, SEM PREVISÃO...) -> null
    ParaData = (x as any) as nullable date =>
        if x = null then null
        else if x is date then x
        else if x is datetime then Date.From(x)
        else if x is number then Date.From(x)
        else try Date.FromText(Text.Trim(Text.From(x)), "pt-BR") otherwise null,

    Normaliza = (x as any) as text =>
        if x = null then "" else Text.Upper(Text.Trim(Text.From(x))),

    // Semana ISO (seg a dom) no padrão da sua tabela: 20261 / 202648
    InfoSemana = (Seg as date) as record =>
        let
            Qui = Date.AddDays(Seg, 3),
            Ano = Date.Year(Qui),
            Num = Number.IntegerDivide(Date.DayOfYear(Qui) - 1, 7) + 1
        in
            [Chave = Number.FromText(Text.From(Ano) & Text.From(Num)), Fim = Date.AddDays(Seg, 6)],

    // ================== JANELA RELATIVA ==================
    SegProxSemana = Date.AddDays(Date.StartOfWeek(DataBase, Day.Monday), 7),
    SegundasUsar  = List.Transform(
                        List.Numbers(0, QtdSemanasHistorico + 1),
                        each Date.AddDays(SegProxSemana, -7 * (QtdSemanasHistorico - _))
                    ),
    IniLeitura = Date.AddDays(List.First(SegundasUsar), -7),                          // seg da semana do 1º retrato
    FimLeitura = List.Min({Date.AddDays(List.Last(SegundasUsar), -3), DataBase}),     // sex da semana do último retrato

    // ================== LEITURA ÚNICA: só colunas e período necessários ==================
    Fonte      = Excel.Workbook(File.Contents(CaminhoArquivo), null, true),
    Aba        = Fonte{[Item = NomeAba, Kind = "Sheet"]}[Data],
    Cabecalhos = Table.PromoteHeaders(Aba, [PromoteAllScalars = true]),
    Colunas    = Table.SelectColumns(Cabecalhos, ColunasUsadas),
    NoPeriodo  = Table.SelectRows(Colunas, each
                     let
                         v  = [DATA RELATÓRIO],
                         dt = if v is datetime then Date.From(v) else if v is date then v else null
                     in
                         dt <> null and dt >= IniLeitura and dt <= FimLeitura
                 ),
    Base = Table.Buffer(
               Table.TransformColumns(NoPeriodo, {
                   {"DATA RELATÓRIO", Date.From, type date},
                   {"Cod", each if _ = null then null else Text.From(_), type nullable text},
                   // ★ NOVO: Previsão Meta como data (textos tipo "SEM PREVISÃO" viram null)
                   {"Previsão Meta", ParaData, type nullable date}
               })
           ),

    // ================== RETRATO DE CADA SEMANA ==================
    Retratos = List.Buffer(List.Distinct(Base[DATA RELATÓRIO])),
    Semanas  = List.Select(
                   List.Transform(SegundasUsar, (Seg) =>
                       let
                           SegAnt = Date.AddDays(Seg, -7),   // segunda da semana do retrato
                           SexAnt = Date.AddDays(Seg, -3),   // sexta da semana do retrato
                           Ret    = List.Max(List.Select(Retratos, each _ >= SegAnt and _ <= SexAnt))   // sexta ou último dia útil até ela
                       in
                           InfoSemana(Seg) & [Retrato = Ret, SegRet = SegAnt, SexRet = SexAnt]
                   ),
                   each [Retrato] <> null
               ),

    // ================== FILTROS + AGRUPAMENTO POR SEMANA ==================
    PorSemana = List.Transform(Semanas, (s) =>
        let
            Filtrado = Table.SelectRows(Base, each
                [DATA RELATÓRIO] = s[Retrato]
                and [DATA DU REAL] = null
                and not List.Contains(StatusExcluir, Normaliza([STATUS]))
                and not List.Contains(FamiliasExcluir, Normaliza([#"FAM."]))
                and (let pdu = ParaData([#"Previsão DU"])    in pdu = null or pdu < s[SegRet] or pdu > s[SexRet])   // DU fora de seg–sex da semana do retrato
                and (let pm  = ParaData([#"Previsão Micro"]) in pm = null or pm <= s[Fim])                         // micro até o fim da semana prevista
            ),
            // ★ NOVO: "Previsão Meta" entra no agrupamento (1 linha por Cod + STATUS + Cluster + Previsão Meta)
            Agrupado = Table.Group(
                           Filtrado,
                           {"Cod", "STATUS", "Cluster Disp. Atual", "Previsão Meta"},
                           {{"Qtde de Lotes", each List.Count(List.Distinct([Lote PA])), Int64.Type}}
                       ),
            ComSemana = Table.AddColumn(Agrupado, "Semana Chave", each s[Chave], Int64.Type)
        in
            Table.Sort(ComSemana, {{"Cod", Order.Ascending}, {"STATUS", Order.Ascending}, {"Previsão Meta", Order.Ascending}})
    ),

    // ================== RELATÓRIO ==================
    Combinado = Table.Combine(PorSemana),
    Relatorio = Table.TransformColumnTypes(
                    Table.SelectColumns(Combinado, {"Cod", "Semana Chave", "STATUS", "Qtde de Lotes", "Cluster Disp. Atual", "Previsão Meta"}),
                    {{"Cod", type text}, {"STATUS", type text}, {"Cluster Disp. Atual", type text}, {"Previsão Meta", type date}}
                ),

    // ================== DEMANDA: MÉTODO DOCNIX e TC levantados? ==================
    // 1 linha por CÓD, para o merge não duplicar linhas do relatório
    DemandaRef = Table.Buffer(
                     Table.Distinct(
                         Table.TransformColumns(
                             Table.SelectColumns(DEMANDA, {"CÓD", "MÉTODO DOCNIX", "TC levantados?"}),
                             {{"CÓD", each if _ = null then null else Text.From(_), type nullable text}}
                         ),
                         {"CÓD"}
                     )
                 ),
    Mesclado = Table.NestedJoin(Relatorio, {"Cod"}, DemandaRef, {"CÓD"}, "DEMANDA", JoinKind.LeftOuter),
    #"DEMANDA Expandido" = Table.ExpandTableColumn(
                               Mesclado, "DEMANDA",
                               {"MÉTODO DOCNIX", "TC levantados?"},
                               {"MÉTODO DOCNIX", "TC levantados?"}
                           )
in
    #"DEMANDA Expandido"
