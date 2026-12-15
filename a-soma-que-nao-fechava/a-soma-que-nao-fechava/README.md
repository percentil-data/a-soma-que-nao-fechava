# A soma que não fechava

**Automação e tratamento de dados com Python + Excel** · Percentil Data

> Dados fictícios, criados para demonstração. Nenhum nome, CNPJ ou valor corresponde a empresa real.

![Antes e depois da planilha](img/planilha-antes-depois.webp)

## A pergunta

Uma construtora controla as compras de três obras numa planilha de seis abas, cada uma preenchida por uma pessoa diferente. Ao somar a coluna Total, o Excel mostra **R$ 1,31 milhão**. Quanto foi gasto de verdade?

**Resposta: R$ 2,89 milhões.** A diferença estava em 719 valores gravados como texto ("R$ 1.807,85", "3,468.57"), que o Excel ignora na soma sem mostrar nenhum erro.

## Os dados

Compras de jan a jun/2026 de três obras fictícias, com os problemas que aparecem numa planilha real:

- datas em 8 formatos, alguns sem o ano ("17/03", "05-jun", "27 de março", número serial);
- 149 grafias diferentes para os mesmos 9 fornecedores, 272 descrições para 28 materiais e 40 jeitos de escrever 9 unidades;
- 43 itens lançados duas vezes, na mesma aba ou em outra;
- CNPJs sem máscara, vazios ou com dígito verificador errado;
- títulos mesclados, subtotais no meio dos dados, linhas em branco e anotações ("pago", "ver NF") na célula de valor;
- valores errados: zero a mais no preço, ou total que não bate com quantidade × preço.

## O método

1. **Leitura de todas as abas.** O script acha o cabeçalho de cada aba, mesmo com nomes e ordens diferentes, e descarta títulos, subtotais, linhas em branco e observações.
2. **Padronização de cada campo.** Datas em todos os formatos, números nos padrões brasileiro e americano (negativo entre parênteses vira devolução), fornecedor, material, unidade, obra e comprador ligados a um cadastro único, nota fiscal padronizada e CNPJ com dígito verificador conferido.
3. **Valores faltantes.** Quantidade, preço ou total vazio é recalculado a partir dos outros dois, e cada cálculo vai para o log.
4. **Duplicatas.** Retiradas da base e listadas numa aba para conferência.
5. **Nada corrigido no chute.** Preço muito fora do padrão do material e total que não fecha vão para a aba **Pendências**, com um valor sugerido. A pessoa decide, e o resumo só usa a sugestão depois da escolha.
6. **Rastreabilidade.** Cada linha da base limpa guarda a aba e a linha de onde veio.

## O resultado

| Indicador | Antes | Depois |
|---|---|---|
| Soma das compras | R$ 1.309.219,83 (soma do Excel) | R$ 2.894.893,10 (após conferir as pendências) |
| Estrutura | 6 abas em layouts diferentes | 1 base, 17 colunas padronizadas |
| Itens | 1.170 linhas de dados | 1.127 itens únicos (43 duplicatas retiradas) |
| Lançamentos suspeitos | misturados aos demais | 29 separados para conferência, com sugestão |
| Tempo para refazer | trabalho manual a cada mês | cerca de 1,5 segundo por execução |

Como a base é fictícia, existe um gabarito para conferir o trabalho. Fora das pendências, a base limpa acertou 100% de datas, obras, fornecedores, CNPJs, materiais, unidades, quantidades, preços e totais. Nenhum item se perdeu e nenhuma duplicata ficou. Aceitas as 29 sugestões, o total bate exatamente com o gabarito.

**Leitura:** o problema não era falta de dados, e sim que o Excel não conseguia ler o que estava lá. Uma soma errada em 55% passa despercebida porque nenhuma célula mostra erro. Com regras explícitas e um log de cada correção, a mesma planilha vira uma base confiável, e o processo se repete todo mês em segundos.

## O que tem aqui

| Arquivo | O que faz |
|---|---|
| `antes/compras_obras_2026_1o_semestre.xlsx` | a planilha original, bagunçada |
| `depois/compras_obras_2026_base_limpa.xlsx` | o resultado, com as abas Leia-me, Base limpa, Resumo, Pendências, Qualidade, Duplicatas removidas e Dicionário |
| `gerar_base_ficticia.py` | cria a base fictícia e o gabarito |
| `limpar_compras.py` | o script de limpeza, com os cadastros de-para |
| `gerar_excel_final.py` | monta o Excel final |
| `validar_contra_gabarito.py` e `_gabarito/` | a conferência da limpeza contra o gabarito |

Vale abrir o Excel final e testar a aba **Pendências**: escolha "Usar sugestão" numa linha e veja o Resumo mudar.

## Como rodar

Precisa de Python 3.10 ou mais novo.

```bash
pip install -r requirements.txt
python gerar_base_ficticia.py      # cria antes/ e _gabarito/
python limpar_compras.py           # limpa e mostra o log no terminal
python gerar_excel_final.py        # grava depois/compras_obras_2026_base_limpa.xlsx
python validar_contra_gabarito.py  # confere a limpeza contra o gabarito
```

Para usar com uma planilha sua: `python limpar_compras.py caminho/da/planilha.xlsx`. Os cadastros de fornecedores, materiais e obras ficam no começo de `limpar_compras.py`.

## Ferramentas

Python (pandas, openpyxl) · Excel (tabelas, validação de dados, formatação condicional e fórmulas que se atualizam com as decisões)

---

**Percentil Data** · Dados que geram decisões · [percentil-data.github.io](https://percentil-data.github.io) · Instagram [@percentildata](https://www.instagram.com/percentildata/)
