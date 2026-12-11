let
    // ★ lê a tabela semanal JÁ CARREGADA nesta pasta (aba Tabela_DemandaSemanal),
    //   em vez de baixar de novo o arquivo do SharePoint a cada atualização da CAP
    Fonte = Excel.CurrentWorkbook(){[Name="Tabela_DemandaSemanal"]}[Content],
    Sel   = Table.SelectColumns(Fonte,
                {"Semana Chave", "MÉTODO DOCNIX", "Cod", "Qtde de Lotes", "Cluster Disp. Atual", "Situação Meta"}),
    Tipos = Table.TransformColumnTypes(Sel, {
                {"Semana Chave", Int64.Type}, {"MÉTODO DOCNIX", type text}, {"Cod", type text},
                {"Qtde de Lotes", type number}, {"Cluster Disp. Atual", type text},
                {"Situação Meta", type text}})
in
    Table.Buffer(Tipos)
