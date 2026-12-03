# Diagnóstico – Status  Programação V0.xlsx (versão enviada em 03/12/2026)

## O que aconteceu
O arquivo é a versão otimizada de 25/11 (tem a aba `Parametros` e o nome `DataHoje`),
mas em 8 dias a formatação condicional voltou a crescer:

| | 25/11 (otimizada) | 03/12 (enviada) | 03/12 (corrigida) |
|---|---|---|---|
| Regras de formatação condicional | ~9.100 | **194.141** | 404 |
| Só na aba "Fam - Torsilax" | 4.776 | **150.565** | 34 |
| Estilos de formatação (dxf) | 37 | 194.158 | 37 |
| Volume que o Excel carrega | ~8,6 MB | 53,5 MB | 7,7 MB |
| Tamanho do .xlsx | 1,0 MB | 3,5 MB | 0,9 MB |

Os outros ajustes continuam valendo: nenhuma fórmula com #REF!, `HOJE()` centralizado,
recuperação automática ligada.

## Como as regras se multiplicam
- O crescimento é **empilhamento na mesma célula**: uma única célula (Torsilax Y33) tinha
  14.428 regras, com a mesma regra repetida até 413 vezes.
- Ele se concentra nas **colunas editáveis de status** (M, P, S, V, Y, AB, AE...), e é pior
  nas linhas 12 a 44 da Torsilax, onde o status é mais atualizado.
- O padrão indica que, ao copiar um status de uma célula para outra, as regras da origem
  são somadas às do destino em vez de substituí-las. Como a célula copiada já carrega as
  regras acumuladas, o crescimento se acelera a cada cópia.
- O arquivo não registra qual gesto (Ctrl+C/Ctrl+V, arrastar, Ctrl+D) nem qual versão do
  Excel (navegador ou desktop) gerou cada regra.

## O que foi feito na versão corrigida
`Status  Programação V0 - OTIMIZADA.xlsx`

A legenda de cores passou a ser **um único conjunto de regras por aba**, aplicado a
colunas inteiras:

| Onde | Regras |
|---|---|
| Colunas da programação (J em diante) | 29 status → cor (APROVADO, AG. ANÁLISE, HPLC, 1/2/3 etc.) |
| Colunas K:L (cluster) | "Crítico", "Estq Interno Abaixo", "Ok" |
| Colunas do analista (O, R, U, X...) | preenchido → verde; "N" → rosa |

Na limpeza de 25/11 as regras foram mantidas exatamente como estavam, em até 160 blocos
por aba. Agora são 3 blocos por aba, o que deixa menos margem para duplicação ao copiar
dentro da aba.

**Conferência:** valores, fórmulas, estilos, proteção e células mescladas idênticos ao
arquivo enviado (221.822 células comparadas). Das ~18.000 células preenchidas, 4 mudam de
cor, todas porque estavam fora do padrão:

| Célula | Valor | Antes | Depois |
|---|---|---|---|
| Fam - Flavonid Y67 | AG. ANÁLISE | verde | azul-escuro (cor do status) |
| Fam - Doralgina P235 | AG. ANÁLISE | verde | azul-escuro (cor do status) |
| Fam - Flavonid V149, V150 | Não tem Amostra | verde | sem cor (não é um status da legenda) |

O arquivo abre no LibreOffice; não foi aberto no Excel.

## Como evitar que volte
1. **Colar só valores** nas colunas de status: `Ctrl+Shift+V` (funciona no navegador e no
   desktop). É o colar normal que leva as regras junto.
2. **Script de manutenção** `SCRIPT - Reaplicar formatação condicional.ts` (Office Script):
   apaga todas as regras e recria o padrão acima em todas as abas. Uso: guia
   **Automatizar → Novo Script → colar o código → Executar**. Pode ser agendado no Power
   Automate. A sintaxe foi validada contra as definições oficiais da Microsoft, mas o
   script **não foi executado** – rodar primeiro numa cópia.
3. **Sinal de alerta:** arquivo acima de ~1,5 MB = regras acumulando; hora de rodar o script.
4. Para refazer a limpeza por aqui: `python3 ferramentas/limpar_planilha.py "entrada.xlsx" "saida.xlsx"`.

## Sobre "não está salvando no SharePoint online"
- O arquivo enviado foi salvo pela última vez em `G:\Controle de Qualidade\Programação diária\`
  (pasta de rede), não no SharePoint. Na pasta de rede não existe salvamento automático nem
  edição simultânea. Se parte da equipe abre pelo G: e parte pelo SharePoint, são dois
  arquivos diferentes, e as alterações de um não aparecem no outro.
- Com 194 mil regras, cada salvamento automático precisa gravar um arquivo de 53 MB por
  dentro, o que é uma causa provável de falha no navegador. Não é possível confirmar isso
  a partir do arquivo.
- As buscas continuam apontando para `G:\...\Quarentena CQPA V1.xlsx`. No navegador esse
  vínculo não atualiza (mostra os últimos valores gravados), mas não impede de salvar.
