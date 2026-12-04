//    Lê a base semanal indo direto à pasta MFV (antes o SharePoint.Files listava o site inteiro).
// ─────────────────────────────────────────────────────────────────────────────
 
let
    URLSite     = "https://hypermarcas.sharepoint.com/sites/ControledeQualidade-PA",
    Biblioteca  = "Documentos Compartilhados",
    Pasta       = "MFV",
    NomeArquivo = "Base Quarentena tratada.xlsx",
    NomeAba     = "Tbela_DemandaSemanal_futura",
 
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
 
    #"Status2 Adicionado" =
        Table.AddColumn(
            #"Tipo Alterado",
            "Status2",
            each
                if [MÉTODO DOCNIX] = "Método não encontrado" then "Sem tempos"
                else if [MÉTODO DOCNIX] = null then "Sem tempos"
                else if [#"TC levantados?"] = "NÃO" then "Sem tempos"
                else "Tempos OK",
            type text
        ),
 
    #"Colunas Selecionadas" =
        Table.SelectColumns(#"Status2 Adicionado",{"Cod", "Semana Chave", "STATUS", "Qtde de Lotes", "Cluster Disp. Atual", "MÉTODO DOCNIX", "TC levantados?", "Status2", "Previsão Meta"}),

    // ★ Previsão Meta: converte para data; textos como "SEM PREVISÃO" ficam como estão
    #"Previsão Meta Tipada" =
        Table.TransformColumns(
            #"Colunas Selecionadas",
            {{"Previsão Meta", each try Date.From(_) otherwise _}}
        )
in
    #"Previsão Meta Tipada"
