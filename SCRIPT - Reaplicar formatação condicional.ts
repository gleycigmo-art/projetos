/**
 * Reaplica a formatação condicional padrão da planilha "Status Programação V0".
 *
 * O que faz, em cada aba listada em ABAS:
 *   1. apaga TODAS as regras de formatação condicional da aba;
 *   2. recria o conjunto padrão (cerca de 34 regras por aba, em colunas inteiras).
 * Não altera valores, fórmulas nem a formatação normal das células.
 *
 * Como usar: Excel > guia "Automatizar" > "Novo Script" > colar este código > "Executar".
 * Rode primeiro em uma CÓPIA do arquivo e confira as cores.
 *
 * Gerado automaticamente a partir das regras do arquivo em 03/12/2026.
 */

// Legenda: [tipo, valor, cor de fundo, cor da fonte, negrito, parar se verdadeiro]
//   tipo "eq" = valor da célula igual a | "ne" = diferente de | "contains" = texto contém
type Regra = [string, string, string | null, string | null, boolean, boolean];
const LEGENDA: Regra[] = [
  ["eq", "\"F1A-HPLC\"", "#CCCC00", null, false, true],
  ["eq", "\"E2-HPLC\"", "#CCCC00", null, false, true],
  ["eq", "\"AG. CONF. PROC - E2\"", "#FFE699", null, false, true],
  ["eq", "\"AG. CONF. PROC - FDE\"", "#0070C0", "#FFFFFF", true, true],
  ["eq", "\"AG. CONF. PROC - OK\"", "#A9D18E", "#000000", false, true],
  ["eq", "\"AG. CONF. MONTAGEM\"", "#7030A0", "#FFFFFF", false, true],
  ["eq", "\"AG. APROVAÇÃO PD\"", "#00B0F0", null, false, true],
  ["eq", "\"AG. ANÁLISE\"", "#003366", "#FFFFFF", false, true],
  ["eq", "\"Em Preparo\"", "#FF33CC", null, false, true],
  ["eq", "\"HPLC\"", "#CCCC00", null, false, true],
  ["eq", "\"CG\"", "#CCCC00", "#000000", false, true],
  ["eq", "\"FIFO\"", "#996633", null, false, true],
  ["eq", "\"FDE FASE 1A\"", "#6600FF", "#FFFFFF", true, true],
  ["eq", "\"FDE FASE 1B\"", "#9966FF", "#FFFFFF", true, true],
  ["eq", "\"RO com GQ\"", "#660033", "#FFFFFF", false, true],
  ["eq", "\"Sem Amostra\"", "#FF0066", null, false, true],
  ["eq", "\"E2\"", "#FFCC99", null, false, true],
  ["eq", "\"E3\"", "#66FFCC", null, false, true],
  ["eq", "\"N/A\"", "#D0CECE", "#D0CECE", false, true],
  ["eq", "\"S\"", "#00B050", "#00B050", false, true],
  ["eq", "\"N\"", "#FF0000", "#FF0000", false, true],
  ["eq", "\"C\"", "#00B0F0", "#00B0F0", false, true],
  ["eq", "1", "#FFFF00", "#000000", true, true],
  ["eq", "2", "#0000FF", "#FFFFFF", true, true],
  ["eq", "3", "#FF9900", "#000000", true, true],
  ["eq", "\"AG. CONFERÊNCIA\"", "#00CCFF", "#000000", false, true],
  ["eq", "\"AG. LEITURA\"", "#990000", "#FFFFFF", false, true],
  ["eq", "\"ROA\"", "#666699", "#FFFFFF", false, true],
  ["eq", "\"APROVADO\"", "#00B050", null, false, true],
  ["contains", "Crítico", "#FF0000", "#FFFFFF", true, true],
  ["contains", "Estq Interno Abaixo", "#FFD966", null, true, true],
  ["contains", "Ok", "#92D050", null, true, true],
  ["eq", "\"N\"", "#FFC7CE", "#9C0006", false, false],
  ["ne", "\"\"", "#00B050", null, false, false],
];

// Para cada aba: lista de [índice na LEGENDA, colunas], na ordem de prioridade.
const ABAS: { aba: string; regras: [number, string][] }[] = [
  { aba: "Fam 8 - Imp", regras: [
    [0, "J:AQ"], [1, "J:AQ"], [2, "J:AQ"], [3, "J:AQ"], [4, "J:AQ"], [5, "J:AQ"], [6, "J:AQ"], [7, "J:AQ"],
    [8, "J:AQ"], [9, "J:AQ"], [10, "J:AQ"], [11, "J:AQ"], [12, "J:AQ"], [13, "J:AQ"], [14, "J:AQ"],
    [15, "J:AQ"], [16, "J:AQ"], [17, "J:AQ"], [18, "J:AQ"], [19, "J:AQ"], [20, "J:AQ"], [21, "J:AQ"],
    [22, "J:AQ"], [23, "J:AQ"], [24, "J:AQ"], [25, "J:AQ"], [26, "J:AQ"], [27, "J:AQ"], [28, "J:AQ"],
    [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
  { aba: "Dissolução", regras: [
    [29, "E:E,L:L,S:S"], [30, "E:E,L:L,S:S"], [31, "E:E,L:L,S:S"], [0, "E:E,L:L,S:S"], [1, "E:E,L:L,S:S"],
    [2, "E:E,L:L,S:S"], [3, "E:E,L:L,S:S"], [4, "E:E,L:L,S:S"], [5, "E:E,L:L,S:S"], [6, "E:E,L:L,S:S"],
    [7, "E:E,L:L,S:S"], [8, "E:E,L:L,S:S"], [9, "E:E,L:L,S:S"], [10, "E:E,L:L,S:S"], [11, "E:E,L:L,S:S"],
    [12, "E:E,L:L,S:S"], [13, "E:E,L:L,S:S"], [14, "E:E,L:L,S:S"], [15, "E:E,L:L,S:S"], [16, "E:E,L:L,S:S"],
    [17, "E:E,L:L,S:S"], [18, "E:E,L:L,S:S"], [19, "E:E,L:L,S:S"], [20, "E:E,L:L,S:S"], [21, "E:E,L:L,S:S"],
    [22, "E:E,L:L,S:S"], [23, "E:E,L:L,S:S"], [24, "E:E,L:L,S:S"], [25, "E:E,L:L,S:S"], [26, "E:E,L:L,S:S"],
    [27, "E:E,L:L,S:S"], [28, "E:E,L:L,S:S"],
  ] },
  { aba: "Fam - Torsilax", regras: [
    [32, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS,AV:AV"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS,AV:AV"], [0, "J:AV"], [1, "J:AV"],
    [2, "J:AV"], [3, "J:AV"], [4, "J:AV"], [5, "J:AV"], [6, "J:AV"], [7, "J:AV"], [8, "J:AV"], [9, "J:AV"],
    [10, "J:AV"], [11, "J:AV"], [12, "J:AV"], [13, "J:AV"], [14, "J:AV"], [15, "J:AV"], [16, "J:AV"],
    [17, "J:AV"], [18, "J:AV"], [19, "J:AV"], [20, "J:AV"], [21, "J:AV"], [22, "J:AV"], [23, "J:AV"],
    [24, "J:AV"], [25, "J:AV"], [26, "J:AV"], [27, "J:AV"], [28, "J:AV"], [29, "K:L"], [30, "K:L"],
    [31, "K:L"],
  ] },
  { aba: "Fam  - Flavonid", regras: [
    [20, "J:K"], [32, "O:O,R:R,U:U,W:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"], [0, "J:AV"], [1, "J:AV"], [2, "J:AV"],
    [3, "J:AV"], [4, "J:AV"], [5, "J:AV"], [6, "J:AV"], [7, "J:AV"], [8, "J:AV"], [9, "J:AV"], [10, "J:AV"],
    [11, "J:AV"], [12, "J:AV"], [13, "J:AV"], [14, "J:AV"], [15, "J:AV"], [16, "J:AV"], [17, "J:AV"],
    [18, "J:AV"], [19, "J:AV"], [21, "J:AV"], [22, "J:AV"], [23, "J:AV"], [24, "J:AV"], [25, "J:AV"],
    [26, "J:AV"], [27, "J:AV"], [28, "J:AV"], [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
  { aba: "Fam - Doralgina", regras: [
    [32, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"], [0, "J:AV"], [1, "J:AV"], [2, "J:AV"],
    [3, "J:AV"], [4, "J:AV"], [5, "J:AV"], [6, "J:AV"], [7, "J:AV"], [8, "J:AV"], [9, "J:AV"], [10, "J:AV"],
    [11, "J:AV"], [12, "J:AV"], [13, "J:AV"], [14, "J:AV"], [15, "J:AV"], [16, "J:AV"], [17, "J:AV"],
    [18, "J:AV"], [19, "J:AV"], [20, "J:AV"], [21, "J:AV"], [22, "J:AV"], [23, "J:AV"], [24, "J:AV"],
    [25, "J:AV"], [26, "J:AV"], [27, "J:AV"], [28, "J:AV"], [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
  { aba: "Fam  - Dipirona", regras: [
    [32, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"], [0, "J:AV"], [1, "J:AV"], [2, "J:AV"],
    [3, "J:AV"], [4, "J:AV"], [5, "J:AV"], [6, "J:AV"], [7, "J:AV"], [8, "J:AV"], [9, "J:AV"], [10, "J:AV"],
    [11, "J:AV"], [12, "J:AV"], [13, "J:AV"], [14, "J:AV"], [15, "J:AV"], [16, "J:AV"], [17, "J:AV"],
    [18, "J:AV"], [19, "J:AV"], [20, "J:AV"], [21, "J:AV"], [22, "J:AV"], [23, "J:AV"], [24, "J:AV"],
    [25, "J:AV"], [26, "J:AV"], [27, "J:AV"], [28, "J:AV"], [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
  { aba: "Fam - Neolefrin", regras: [
    [32, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"], [0, "J:AT"], [1, "J:AT"], [2, "J:AT"],
    [3, "J:AT"], [4, "J:AT"], [5, "J:AT"], [6, "J:AT"], [7, "J:AT"], [8, "J:AT"], [9, "J:AT"], [10, "J:AT"],
    [11, "J:AT"], [12, "J:AT"], [13, "J:AT"], [14, "J:AT"], [15, "J:AT"], [16, "J:AT"], [17, "J:AT"],
    [18, "J:AT"], [19, "J:AT"], [20, "J:AT"], [21, "J:AT"], [22, "J:AT"], [23, "J:AT"], [24, "J:AT"],
    [25, "J:AT"], [26, "J:AT"], [27, "J:AT"], [28, "J:AT"], [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
  { aba: "Fam - Losartana", regras: [
    [32, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP"], [0, "J:AS"], [1, "J:AS"], [2, "J:AS"],
    [3, "J:AS"], [4, "J:AS"], [5, "J:AS"], [6, "J:AS"], [7, "J:AS"], [8, "J:AS"], [9, "J:AS"], [10, "J:AS"],
    [11, "J:AS"], [12, "J:AS"], [13, "J:AS"], [14, "J:AS"], [15, "J:AS"], [16, "J:AS"], [17, "J:AS"],
    [18, "J:AS"], [19, "J:AS"], [20, "J:AS"], [21, "J:AS"], [22, "J:AS"], [23, "J:AS"], [24, "J:AS"],
    [25, "J:AS"], [26, "J:AS"], [27, "J:AS"], [28, "J:AS"], [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
  { aba: " Fam - Dermo - Semissólidos", regras: [
    [32, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP,AS:AS"], [0, "J:AS"], [1, "J:AS"], [2, "J:AS"],
    [3, "J:AS"], [4, "J:AS"], [5, "J:AS"], [6, "J:AS"], [7, "J:AS"], [8, "J:AS"], [9, "J:AS"], [10, "J:AS"],
    [11, "J:AS"], [12, "J:AS"], [13, "J:AS"], [14, "J:AS"], [15, "J:AS"], [16, "J:AS"], [17, "J:AS"],
    [18, "J:AS"], [19, "J:AS"], [20, "J:AS"], [21, "J:AS"], [22, "J:AS"], [23, "J:AS"], [24, "J:AS"],
    [25, "J:AS"], [26, "J:AS"], [27, "J:AS"], [28, "J:AS"], [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
  { aba: "Fam - Liquidos", regras: [
    [32, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP"], [0, "J:AQ"], [1, "J:AQ"], [2, "J:AQ"],
    [3, "J:AQ"], [4, "J:AQ"], [5, "J:AQ"], [6, "J:AQ"], [7, "J:AQ"], [8, "J:AQ"], [9, "J:AQ"], [10, "J:AQ"],
    [11, "J:AQ"], [12, "J:AQ"], [13, "J:AQ"], [14, "J:AQ"], [15, "J:AQ"], [16, "J:AQ"], [17, "J:AQ"],
    [18, "J:AQ"], [19, "J:AQ"], [20, "J:AQ"], [21, "J:AQ"], [22, "J:AQ"], [23, "J:AQ"], [24, "J:AQ"],
    [25, "J:AQ"], [26, "J:AQ"], [27, "J:AQ"], [28, "J:AQ"], [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
  { aba: "Fam - Estéreis - Aerossóis", regras: [
    [32, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP"], [0, "J:AQ"], [1, "J:AQ"], [2, "J:AQ"],
    [3, "J:AQ"], [4, "J:AQ"], [5, "J:AQ"], [6, "J:AQ"], [7, "J:AQ"], [8, "J:AQ"], [9, "J:AQ"], [10, "J:AQ"],
    [11, "J:AQ"], [12, "J:AQ"], [13, "J:AQ"], [14, "J:AQ"], [15, "J:AQ"], [16, "J:AQ"], [17, "J:AQ"],
    [18, "J:AQ"], [19, "J:AQ"], [20, "J:AQ"], [21, "J:AQ"], [22, "J:AQ"], [23, "J:AQ"], [24, "J:AQ"],
    [25, "J:AQ"], [26, "J:AQ"], [27, "J:AQ"], [28, "J:AQ"], [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
  { aba: "Fam FQ", regras: [
    [32, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP"],
    [33, "O:O,R:R,U:U,X:X,AA:AA,AD:AD,AG:AG,AJ:AJ,AM:AM,AP:AP"], [0, "J:AS"], [1, "J:AS"], [2, "J:AS"],
    [3, "J:AS"], [4, "J:AS"], [5, "J:AS"], [6, "J:AS"], [7, "J:AS"], [8, "J:AS"], [9, "J:AS"], [10, "J:AS"],
    [11, "J:AS"], [12, "J:AS"], [13, "J:AS"], [14, "J:AS"], [15, "J:AS"], [16, "J:AS"], [17, "J:AS"],
    [18, "J:AS"], [19, "J:AS"], [20, "J:AS"], [21, "J:AS"], [22, "J:AS"], [23, "J:AS"], [24, "J:AS"],
    [25, "J:AS"], [26, "J:AS"], [27, "J:AS"], [28, "J:AS"], [29, "K:L"], [30, "K:L"], [31, "K:L"],
  ] },
];

function main(workbook: ExcelScript.Workbook) {
  const resumo: string[] = [];
  for (const cfg of ABAS) {
    const sheet = workbook.getWorksheet(cfg.aba);
    if (!sheet) {
      resumo.push(`Aba não encontrada (ignorada): "${cfg.aba}"`);
      continue;
    }
    try {
      sheet.getRange().clearAllConditionalFormats();
      // Cada regra nova entra no topo da lista de prioridade, por isso
      // a criação vai da última para a primeira.
      let criadas = 0;
      for (let i = cfg.regras.length - 1; i >= 0; i--) {
        const [indice, colunas] = cfg.regras[i];
        const [tipo, valor, fundo, fonte, negrito, parar] = LEGENDA[indice];
        const alvo = colunas.indexOf(",") >= 0 ? sheet.getRanges(colunas) : sheet.getRange(colunas);
        let cf: ExcelScript.ConditionalFormat;
        let formato: ExcelScript.ConditionalRangeFormat;
        if (tipo === "contains") {
          cf = alvo.addConditionalFormat(ExcelScript.ConditionalFormatType.containsText);
          const texto = cf.getTextComparison()!;
          texto.setRule({ operator: ExcelScript.ConditionalTextOperator.contains, text: valor });
          formato = texto.getFormat();
        } else {
          cf = alvo.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue);
          const celula = cf.getCellValue()!;
          celula.setRule({
            formula1: "=" + valor,
            operator: tipo === "ne"
              ? ExcelScript.ConditionalCellValueOperator.notEqualTo
              : ExcelScript.ConditionalCellValueOperator.equalTo,
          });
          formato = celula.getFormat();
        }
        if (fundo) formato.getFill().setColor(fundo);
        if (fonte) formato.getFont().setColor(fonte);
        if (negrito) formato.getFont().setBold(true);
        cf.setStopIfTrue(parar);
        criadas++;
      }
      resumo.push(`OK  "${cfg.aba}": ${criadas} regras recriadas`);
    } catch (erro) {
      resumo.push(`ERRO em "${cfg.aba}": ${erro}`);
    }
  }
  console.log(resumo.join("\n"));
}
