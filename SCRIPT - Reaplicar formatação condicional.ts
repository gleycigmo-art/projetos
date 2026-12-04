const SENHA: string = "";   // <<< ESCREVA AQUI, ENTRE AS ASPAS, A SENHA DE PROTEÇÃO DAS ABAS "Fam"

/**
 * Limpa e reaplica a formatação condicional da planilha "Status Programação".
 *
 * O que faz em cada aba que tem o cabeçalho "Entrada CQ" na coluna D (e na aba "Dissolução"):
 *   1. apaga TODAS as regras de formatação condicional da aba (inclusive as duplicadas);
 *   2. recria só as regras necessárias (cerca de 35 por aba).
 * Não altera valores, fórmulas, listas suspensas, proteção nem a formatação normal das células.
 *
 * As colunas são encontradas sozinhas pela linha de cabeçalho ("Entrada CQ"):
 *   - coluna com título "T"            -> turno; a da esquerda é o status;
 *   - coluna logo depois do "T"        -> Responsável (verde quando preenchida);
 *   - coluna seguinte                  -> Particularidade (sem cores de status);
 *   - colunas K e L                    -> cluster (Crítico / Estq Interno Abaixo / Ok).
 * Por isso continua funcionando se forem incluídas novas colunas de teste no mesmo padrão.
 *
 * Como usar: Excel > guia "Automatizar" > "Novo Script" > colar este código > "Executar".
 * Rode quando ninguém estiver editando o arquivo e confira o resumo no painel de saída.
 *
 * Abas protegidas: a senha vai na PRIMEIRA LINHA deste script (const SENHA = "...").
 * O script suspende a proteção só durante a execução e a devolve como estava.
 * Não deixe o script salvo com a senha escrita: apague a senha depois de usar.
 */

// Legenda: [tipo, valor, cor de fundo, cor da fonte, negrito, parar se verdadeiro]
//   tipo "eq" = valor da célula igual a | "ne" = diferente de | "contains" = texto contém
type Regra = [string, string, string | null, string | null, boolean, boolean];

// Cores dos status (na ordem de prioridade). Para incluir um status novo, copie uma linha.
const STATUS: Regra[] = [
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
];

// Colunas de cluster (K e L) – vindas da planilha de quarentena.
const CLUSTER: Regra[] = [
  ["contains", "Crítico", "#FF0000", "#FFFFFF", true, true],
  ["contains", "Estq Interno Abaixo", "#FFD966", null, true, true],
  ["contains", "Ok", "#92D050", null, true, true],
];

// Colunas "Responsável": rosa quando "N", verde quando preenchida.
const RESPONSAVEL: Regra[] = [
  ["eq", "\"N\"", "#FFC7CE", "#9C0006", false, false],
  ["ne", "\"\"", "#00B050", null, false, false],
];

const COLUNA_CLUSTER = "K:L";
const PRIMEIRA_COLUNA = "J";          // início da área com cores de status
const ABA_DISSOLUCAO = "Dissolução";  // layout próprio: status nas colunas E, L e S
const COLUNAS_DISSOLUCAO = "E:E,L:L,S:S";
const LINHAS_PROCURA = 300;           // procura "Entrada CQ" nas primeiras linhas da coluna D

function letra(indice: number): string {   // 0 -> A, 25 -> Z, 26 -> AA
  let n = indice + 1;
  let s = "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function numero(col: string): number {     // A -> 0
  let n = 0;
  for (const ch of col) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function texto(v: string | number | boolean): string {
  return String(v === null || v === undefined ? "" : v).trim();
}

// Junta colunas vizinhas em faixas: [9,10,11,13] -> "J:L,N:N"
function faixas(colunas: number[]): string {
  const ord = colunas.slice().sort((a, b) => a - b);
  const partes: string[] = [];
  let i = 0;
  while (i < ord.length) {
    let j = i;
    while (j + 1 < ord.length && ord[j + 1] === ord[j] + 1) j++;
    partes.push(letra(ord[i]) + ":" + letra(ord[j]));
    i = j + 1;
  }
  return partes.join(",");
}

type Passo = { colunas: string; regra: Regra | null; semCor?: string };

// Monta a lista de regras da aba, na ordem de prioridade (a primeira vence).
function planejar(sheet: ExcelScript.Worksheet): Passo[] | null {
  if (sheet.getName() === ABA_DISSOLUCAO) {
    return CLUSTER.concat(STATUS).map((r) => ({ colunas: COLUNAS_DISSOLUCAO, regra: r }));
  }
  const colD = sheet.getRange("D1:D" + LINHAS_PROCURA).getValues();
  let linha = -1;
  for (let i = 0; i < colD.length; i++) {
    if (texto(colD[i][0]) === "Entrada CQ") { linha = i; break; }
  }
  if (linha < 0) return null;   // não é uma aba de família

  const usada = sheet.getUsedRange();
  if (!usada) return null;
  const largura = usada.getColumnIndex() + usada.getColumnCount();
  const cab = sheet.getRangeByIndexes(linha, 0, 1, largura).getValues()[0].map((v: string | number | boolean) => texto(v));
  let ultima = -1;
  for (let c = 0; c < cab.length; c++) if (cab[c] !== "") ultima = c;

  const inicio = numero(PRIMEIRA_COLUNA);
  const resp: number[] = [];
  const partic: number[] = [];
  for (let c = numero("M"); c <= ultima; c++) {
    if (cab[c].toUpperCase() === "T") { resp.push(c + 1); partic.push(c + 2); }
  }
  const status: number[] = [];
  for (let c = inicio; c <= Math.max(ultima, inicio); c++) {
    if (partic.indexOf(c) < 0) status.push(c);
  }

  const passos: Passo[] = [];
  if (resp.length > 0) {
    const r = faixas(resp);
    const titulo = cab[resp[0]];
    // o título "Responsável Análise" das linhas de cabeçalho não fica verde
    if (titulo !== "") passos.push({ colunas: r, regra: null, semCor: titulo });
    for (const regra of RESPONSAVEL) passos.push({ colunas: r, regra });
  }
  for (const regra of STATUS) passos.push({ colunas: faixas(status), regra });
  for (const regra of CLUSTER) passos.push({ colunas: COLUNA_CLUSTER, regra });
  return passos;
}

function criar(sheet: ExcelScript.Worksheet, p: Passo) {
  const alvo = sheet.getRanges(p.colunas);
  if (p.regra === null) {
    const cf = alvo.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue);
    cf.getCellValue()!.setRule({
      formula1: "=\"" + (p.semCor ?? "").replace(/"/g, "\"\"") + "\"",
      operator: ExcelScript.ConditionalCellValueOperator.equalTo,
    });
    cf.setStopIfTrue(true);   // sem formato: só impede as regras de baixo
    return;
  }
  const [tipo, valor, fundo, fonte, negrito, parar] = p.regra;
  let cf: ExcelScript.ConditionalFormat;
  let formato: ExcelScript.ConditionalRangeFormat;
  if (tipo === "contains") {
    cf = alvo.addConditionalFormat(ExcelScript.ConditionalFormatType.containsText);
    const t = cf.getTextComparison()!;
    t.setRule({ operator: ExcelScript.ConditionalTextOperator.contains, text: valor });
    formato = t.getFormat();
  } else {
    cf = alvo.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue);
    const v = cf.getCellValue()!;
    v.setRule({
      formula1: "=" + valor,
      operator: tipo === "ne"
        ? ExcelScript.ConditionalCellValueOperator.notEqualTo
        : ExcelScript.ConditionalCellValueOperator.equalTo,
    });
    formato = v.getFormat();
  }
  if (fundo) formato.getFill().setColor(fundo);
  if (fonte) formato.getFont().setColor(fonte);
  if (negrito) formato.getFont().setBold(true);
  cf.setStopIfTrue(parar);
}

// Libera a aba protegida durante a execução.
// Devolve como liberou: "nada" (não estava protegida), "pausa" ou "desprotegida".
function liberar(sheet: ExcelScript.Worksheet): string {
  const prot = sheet.getProtection();
  if (!prot.getProtected() || prot.getIsPaused()) return "nada";
  if (prot.getIsPasswordProtected() && SENHA === "") {
    throw new Error("aba protegida por senha: escreva a senha na primeira linha do script");
  }
  if (prot.getCanPauseProtection()) {
    prot.pauseProtection(SENHA);   // suspende só para esta execução
    return "pausa";
  }
  prot.unprotect(SENHA);
  return "desprotegida";
}

// Devolve a proteção como estava antes.
function restaurar(sheet: ExcelScript.Worksheet, modo: string, opcoes: ExcelScript.WorksheetProtectionOptions) {
  const prot = sheet.getProtection();
  if (modo === "pausa") prot.resumeProtection();
  if (modo === "desprotegida") prot.protect(opcoes, SENHA);
}

function main(workbook: ExcelScript.Workbook) {
  const resumo: string[] = [];
  for (const sheet of workbook.getWorksheets()) {
    const nome = sheet.getName();
    let modo = "nada";
    let opcoes: ExcelScript.WorksheetProtectionOptions = {};
    try {
      const passos = planejar(sheet);
      if (!passos) continue;
      opcoes = sheet.getProtection().getSavedOptions();
      modo = liberar(sheet);
      const antes = sheet.getRange().getConditionalFormats().length;
      sheet.getRange().clearAllConditionalFormats();
      // cada regra nova entra no topo da prioridade, por isso cria da última para a primeira
      for (let i = passos.length - 1; i >= 0; i--) criar(sheet, passos[i]);
      resumo.push(`OK   ${nome}: ${antes} regras -> ${passos.length}`);
    } catch (erro) {
      resumo.push(`ERRO ${nome}: ${erro}`);
    }
    try {
      restaurar(sheet, modo, opcoes);
    } catch (erro) {
      resumo.push(`ATENÇÃO ${nome}: não consegui proteger de novo (${erro})`);
    }
  }
  console.log(resumo.join("\n"));
}
