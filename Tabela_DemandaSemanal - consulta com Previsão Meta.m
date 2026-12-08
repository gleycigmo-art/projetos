//    Lê a base semanal indo direto à pasta MFV (antes o SharePoint.Files listava o site inteiro).
//    ★ Sinaliza os lotes cujo lead time (Previsão Meta) vence DENTRO da semana da linha
//      (ex.: Semana Chave 202650 = 07/12 a 13/12 → "SIM" se a Previsão Meta estiver entre 07/12 e 13/12).
//      Nenhuma linha é removida; a CAP_PROPOSTA usa a coluna "Vence LT na Semana" para o % Venc. LT.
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

    // Semana Chave (ano + semana ISO, ex.: 20261 / 202650) -> segunda que abre a semana
    IniDaSemana = (Chave as number) as date =>
        let
            Txt  = Text.From(Chave),
            Ano  = Number.FromText(Text.Start(Txt, 4)),
            Num  = Number.FromText(Text.Middle(Txt, 4)),
            Seg1 = Date.StartOfWeek(#date(Ano, 1, 4), Day.Monday)   // segunda da semana 1 (ISO)
        in
            Date.AddDays(Seg1, 7 * (Num - 1)),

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

    // Previsão Meta como data
    #"Previsão Meta Data" =
        Table.TransformColumns(
            #"Tipo Alterado",
            {{"Previsão Meta", ParaData, type nullable date}}
        ),

    #"Status2 Adicionado" =
        Table.AddColumn(
            #"Previsão Meta Data",
            "Status2",
            each
                if [MÉTODO DOCNIX] = "Método não encontrado" then "Sem tempos"
                else if [MÉTODO DOCNIX] = null then "Sem tempos"
                else if [#"TC levantados?"] = "NÃO" then "Sem tempos"
                else "Tempos OK",
            type text
        ),

    // ★ NOVO: lead time vence na semana? (Previsão Meta entre a segunda e o domingo da Semana Chave)
    #"Vence LT Adicionado" =
        Table.AddColumn(
            #"Status2 Adicionado",
            "Vence LT na Semana",
            each
                let
                    pm  = [Previsão Meta],
                    ini = IniDaSemana([Semana Chave])
                in
                    if pm = null then "SEM PREVISÃO"
                    else if pm >= ini and pm <= Date.AddDays(ini, 6) then "SIM"
                    else "NÃO",
            type text
        ),

    #"Colunas Selecionadas" =
        Table.SelectColumns(#"Vence LT Adicionado",{"Cod", "Semana Chave", "STATUS", "Qtde de Lotes", "Cluster Disp. Atual", "MÉTODO DOCNIX", "TC levantados?", "Status2", "Previsão Meta", "Vence LT na Semana"})
in
    #"Colunas Selecionadas"
