# Metodologia de classificação

Versão anonimizada da metodologia usada no projeto. Nomes de pessoas e fornecedores foram substituídos por papéis.

## Fontes
- Extrato da conta Stone (CSV separado por vírgula): 94 lançamentos, de 06 a 30/11/2026.
- Extrato da segunda conta (CSV separado por `;`): 209 lançamentos, de 05 a 28/11/2026.
- Planilha de fechamento manual do cliente (primeira quinzena), usada para validar as regras.

## Camadas
- **base_analitica**: 1 linha por lançamento + natureza, grupo, subcategoria, confiança, regra e observação.
- **base_sintetica**: agregado por mês × natureza × grupo × subcategoria (alimenta o dashboard).
- **resumo_clinica**: DRE gerencial simplificada + ponte até a variação de caixa.
- **pendencias**: lançamentos com confiança baixa ou sem regra, para validar com o cliente.
- **regras_classificacao**: o de-para usado.

## Natureza
| Natureza | O que entra | Entra no resultado? |
|---|---|---|
| Clínica | Receita, devoluções, insumos, marketing, aluguel | Sim |
| Pessoal | Gastos da família pagos pela conta da clínica | Não |
| Não operacional | CDB, retiradas da sócia, aportes do sócio | Não |
| A confirmar | Sem informação suficiente | Não (até ser classificado) |

## Confiança
- **Alta**: identificado no extrato ou confirmado pelo cliente.
- **Média**: inferido pelo tipo de estabelecimento.
- **Baixa**: palpite; vai para a aba de pendências.

## Decisões principais
- Repasses da maquininha ("Stone Principal", 35% da receita) tratados como receita. Era uma premissa, confirmada depois com o cliente.
- Entradas vindas do sócio = transferências do casal, não receita.
- Aplicação e resgate de CDB no mesmo grupo: no mês, o líquido ficou praticamente zero.
- Devolução de fornecedor reduz o custo de insumos.
- Pix pequenos para pessoas físicas sem identificação foram lançados como pessoais, por orientação do cliente.
- Consórcio, energia e internet da casa = pessoal.

## Validação
- Conciliação automática: a variação de caixa calculada precisa bater com a soma dos extratos (diferença de R$ 0,00 em novembro).
- Reprocessamento: ao receber o extrato completo, as 103 linhas da primeira quinzena saíram com a mesma classificação da versão manual.
- Pendências fechadas em rodadas de perguntas ao cliente, até 100% dos lançamentos classificados.
