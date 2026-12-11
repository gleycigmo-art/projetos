# Ajuste 11/12/2026: CAP semanal com vencimento da Previsão Meta

Base: `MFV_CQPA_2026_Oficial_11.12.xlsb`.

## O que muda

1. **`Tabela_DemandaSemanal`:** sai o filtro que tirava os lotes com Previsão Meta depois do domingo da semana. **Todos os lotes da Base Quarentena tratada entram.** A nova coluna **Situação Meta** sinaliza cada linha em relação à Semana Chave dela:
   - `Já vencido`: Previsão Meta antes da segunda-feira da semana
   - `Vence na semana`: de segunda a domingo da semana
   - `Vence depois`: depois do domingo
   - `Sem previsão`: sem data
2. **`SRC_DEM_SEMANAL`:** passa a ler também a coluna Situação Meta.
3. **`DEMANDA_MPR` (visão semanal):** soma, por método, os lotes "Vence na semana" e "Já vencido". Na visão mensal essas colunas ficam vazias. Além disso, **AG** no Cluster Disp. Atual passa a contar como crítico (junto com Crítico DDE e Crítico PV) no % Críticos.
4. **`CAP_PROPOSTA`:** duas colunas novas no fim, **% Vence na Semana** e **% Já Vencido**. As duas são calculadas sobre a Soma Demanda Media da própria linha, com os mesmos métodos usados na demanda e o mesmo caminho do "% Críticos". Na visão mensal ficam em branco.

Como o filtro saiu, a demanda semanal da CAP passa a contar todos os lotes. Isso também vale para o rodapé e para as tabelas dinâmicas da aba Tabela_DemandaSemanal. Por isso CM, HC e carregamento da visão semanal sobem em relação ao arquivo de 11/12.

## Como aplicar (numa cópia do arquivo)

1. Dados → Consultas e Conexões. Para cada uma das 4 consultas: botão direito → Editar → Página Inicial → Editor Avançado. Apague tudo e cole o conteúdo do arquivo `.m` com o mesmo nome. Clique em Concluído.
2. Feche o Power Query **sem atualizar tudo ainda**.
3. **Atualize primeiro a `Tabela_DemandaSemanal`** (botão direito na tabela da aba → Atualizar). A CAP lê essa tabela da planilha e precisa que a coluna Situação Meta já exista. A coluna entra em K; a coluna K da aba precisa estar vazia (hoje está).
4. Só então faça **Dados → Atualizar Tudo**.

## O que conferir

Na aba Tabela_DemandaSemanal, filtrando a Semana Chave 202651:

| Situação Meta | Lotes (dados de 11/12) |
|---|---|
| Vence na semana | 171 |
| Já vencido | 67 |
| Vence depois | 16 (eram os lotes que o filtro tirava) |
| Sem previsão | 1 |
| **Total** | **255** |

Esses números são do retrato carregado em 11/12. Se a base de quarentena mudou, os totais mudam junto.

Na CAP, com o FILTRO_DATA na semana 202651: cada linha mostra o % da demanda dela que vence na semana e o % que já venceu. O que sobra até 100% são os lotes "Vence depois" e "Sem previsão" daquela linha.

## Para desfazer

Cole de volta as 4 consultas do arquivo `consultas_power_query_11.12_original.m` (texto original, sem alteração).
