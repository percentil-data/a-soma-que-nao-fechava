# Case Percentil Data — A soma que não fechava

**Serviço demonstrado:** automação e tratamento de dados (Python + Excel) · **Dados:** fictícios, criados para demonstração · **Período:** compras de jan a jun/2026

## Problema
Uma construtora controla as compras de três obras numa planilha de seis abas, cada uma preenchida por uma pessoa diferente. Ao somar a coluna Total, o Excel mostra **R$ 1,31 milhão**. O gasto real é **R$ 2,89 milhões**. A diferença some em 719 valores gravados como texto ("R$ 1.807,85", "3,468.57"), que o Excel simplesmente ignora na soma.

Além disso:
- as datas aparecem em 8 formatos, alguns sem o ano ("17/03", "05-jun", "27 de março", número serial);
- há 149 grafias diferentes para os mesmos 9 fornecedores, 272 descrições para 28 materiais e 40 jeitos de escrever 9 unidades;
- 43 itens foram lançados duas vezes, na mesma aba ou em outra;
- existem CNPJs sem máscara, vazios ou com dígito verificador errado;
- aparecem títulos mesclados, linhas de subtotal no meio dos dados, linhas em branco e anotações ("pago", "ver NF") dentro da célula de valor;
- alguns valores estão errados: zero a mais no preço, ou total que não bate com quantidade × preço.

## O que foi feito
- **Leitura de todas as abas.** O script encontra o cabeçalho de cada uma, mesmo com nomes e ordens diferentes, e descarta títulos, subtotais, linhas em branco e observações.
- **Padronização de cada campo:**
  - datas lidas em todos os formatos;
  - números lidos nos padrões brasileiro e americano, com negativos entre parênteses tratados como devolução;
  - fornecedor, material, unidade, obra e comprador ligados a um cadastro único (de-para com tolerância a erro de digitação);
  - número da nota fiscal padronizado;
  - CNPJ com dígito verificador conferido e completado pelo cadastro do fornecedor.
- **Valores faltantes:** quantidade, preço ou total vazio é recalculado a partir dos outros dois, sempre registrado no log.
- **Duplicatas:** retiradas da base, e listadas numa aba para conferência.
- **Nada corrigido no chute.** Preço muito fora do padrão do material e total que não fecha vão para a aba **Pendências**, com um valor sugerido. A decisão é da pessoa. O resumo só usa a sugestão depois que ela escolhe.
- **Rastreabilidade:** cada linha da base limpa guarda a aba e a linha de onde veio.

## Resultados
| Indicador | Antes | Depois |
|---|---|---|
| Soma das compras | R$ 1.309.219,83 (soma do Excel) | R$ 2.894.893,10 (após conferir as pendências) |
| Estrutura | 6 abas em layouts diferentes | 1 base, 17 colunas padronizadas |
| Itens | 1.170 linhas de dados | 1.127 itens únicos (43 duplicatas retiradas) |
| Lançamentos suspeitos | misturados aos demais | 29 separados para conferência, com sugestão |
| Tempo para refazer | trabalho manual a cada mês | cerca de 1,5 segundo por execução |

Como a base é fictícia, existe um gabarito para conferir o trabalho. Fora das pendências, a base limpa acertou 100% de datas, obras, fornecedores, CNPJs, materiais, unidades, quantidades, preços e totais. Nenhum item se perdeu e nenhuma duplicata ficou. Os 29 erros de valor plantados foram todos para a aba de pendências. Aceitas as 29 sugestões, o total bate exatamente com o gabarito.

## Leitura
O problema da planilha não era falta de dados: o Excel não conseguia ler o que estava lá. Uma soma errada em 55% passa despercebida porque nenhuma célula mostra erro. Com regras explícitas e um log de cada correção, a mesma planilha vira uma base confiável. E o processo pode ser repetido todo mês em segundos.

## Arquivos
- antes/compras_obras_2026_1o_semestre.xlsx: a planilha original, bagunçada.
- depois/compras_obras_2026_base_limpa.xlsx: o resultado, com as abas Leia-me, Base limpa, Resumo, Pendências, Qualidade, Duplicatas removidas e Dicionário.
- limpar_compras.py: o script de limpeza, com os cadastros de-para.
- gerar_excel_final.py: monta o Excel final.
- gerar_base_ficticia.py: cria a base fictícia e o gabarito.
- validar_contra_gabarito.py e _gabarito/: a conferência da limpeza contra o gabarito.
- imagens/: o antes e depois e o carrossel do Instagram.
