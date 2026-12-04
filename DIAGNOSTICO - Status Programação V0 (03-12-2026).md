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

## Listas suspensas de status e turno
Arquivo: `Status  Programação V0 - OTIMIZADA - COM LISTAS.xlsx` (a versão otimizada acima, mais as listas).

- **Aba nova `Listas`** (última aba): status em `A2:A15`, **10 linhas em branco de reserva**
  (`A16:A25`) já incluídas na lista, turnos em `C2:C5` (1, 2, 3, s). Um status novo digitado
  numa linha de reserva aparece na lista suspensa na hora.
- **Onde foi aplicada:** nas 11 abas "Fam" (inclui a oculta `Fam 8 - Imp`), nas colunas de
  status (M, P, S, ...) e na coluna "Prog." ao lado, somente nas linhas de dados – 90.518
  células. Linhas de cabeçalho e colunas "Observação" ficaram de fora. `Dissolução` não tem
  esses campos e não foi alterada.
- **Tipo aviso, não bloqueio:** digitar algo fora da lista abre a pergunta "Deseja manter
  assim mesmo?". Motivo: hoje há 243 células de status com valores fora da lista enviada.
- A lista de analistas que já existia nas colunas "Backup" foi mantida.
- Um status novo **não ganha cor sozinho**: precisa de regra na formatação condicional (e na
  legenda do script de manutenção).
- Colar com `Ctrl+V` por cima de uma célula ainda substitui a lista dela; `Ctrl+Shift+V` preserva.
- Para aplicar em outra versão do arquivo: `python3 ferramentas/adicionar_listas.py "entrada.xlsx" "saida.xlsx"`.

Valores em uso nas colunas de status que não estão na lista (candidatos às linhas de reserva):
`FEITO NO PI - OK` (~100, com variações de maiúsculas), `Investigação` (19), `Validação` (8),
`Não fazer` (7), `Parcial` (4), `AG. RELATÓRIO` (4), `RO COM GQ` (4), além de anotações livres.
Na coluna de turno: `2-` (8), `1--` (4), `3-` (3), `d` (1).

### Senha na coluna de turno
A coluna "Prog." (turno: N, Q, T, ...) já pedia senha antes das listas: nas abas "Fam" a
planilha é protegida e essas colunas estão dentro das faixas "BLOQUEADAS" (Revisão →
Permitir a Edição de Intervalos), tanto no arquivo de 25/11 quanto no de 03/12. Status e
"Backup" ficam em faixas sem senha. As listas suspensas não mexeram na proteção.

`Status  Programação V0 - OTIMIZADA - COM LISTAS - TURNO LIVRE.xlsx` é o mesmo arquivo com o
turno liberado: as células de turno das linhas de dados saíram das faixas com senha e
entraram em faixas sem senha (`Turno_1`, `Turno_2`, ...). Cabeçalhos, fórmulas e as demais
colunas continuam protegidos exatamente como estavam. Nessa versão **qualquer pessoa** pode
alterar o turno. Para refazer em outra versão:
`python3 ferramentas/liberar_turno.py "entrada.xlsx" "saida.xlsx"`.

## Versão V4 (04/12) e script novo de limpeza
- `Status  Programação V4 (1).xlsx` (com a coluna "Particularidade" em cada teste) já voltou a
  ter **59.459 regras** de formatação condicional (eram 404) e 59 mil estilos de regra.
- O `SCRIPT - Reaplicar formatação condicional.ts` foi refeito: ele **encontra as colunas
  sozinho** pela linha de cabeçalho ("Entrada CQ" na coluna D; título "T" = turno; à esquerda
  o status; à direita Responsável e Particularidade), então continua certo se novas colunas
  de teste forem incluídas no mesmo padrão. Recria 35 regras por aba "Fam" (32 em
  `Fam 8 - Imp` e `Dissolução`).
- Abas protegidas: preencher `SENHA` no início do script; a proteção é suspensa só durante a
  execução e volta como estava.
- Teste feito aqui: o script foi executado numa simulação com os dados do V4 e as cores
  resultantes foram comparadas célula a célula com as atuais: só muda `Fam - Torsilax` W12
  (nome de responsável sem o verde, que passa a ficar verde). Os títulos "Responsável
  Análise" continuam sem cor. O script não foi executado no Excel real.
