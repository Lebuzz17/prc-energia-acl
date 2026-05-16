# Formatos de PDF identificados

Cada comercializadora publica o PRC em um layout próprio. Esta documentação cataloga os 8 formatos identificados na calibração — útil para entender o código do parser e adicionar novos formatos.

## 1. Cemig

Header com nome do submercado seguido de 6 números na mesma linha:

```
NORDESTE 263 254 244 299 287 276
```

Interpretação: 3 valores Convencional (Anual, Trianual, Quinquenal) + 3 valores I50.

## 2. Ecom

Valor único por prazo, mesmo valor aplicado para todos os submercados:

```
1 ano    320
3 anos   300
5 anos   280
```

## 3. Electra

Cabeçalho misto tipo + prazo + período de fornecimento + valores:

```
Incentivada 50% Anual jan/25 dez/25 186 186 181 181
```

Os 4 valores correspondem aos 4 submercados (SE/CO, S, NE, N).

## 4. Engie

Linhas com `Preço` seguido dos valores; submercado vem em linhas anteriores como contexto:

```
SE/CO
Preço 338,00 277,00 251,00
```

Submercado é "contextual" — vale para as próximas N linhas até aparecer outro submercado.

## 5. Matrix

Cabeçalho do tipo + submercado + 8 valores (anos absolutos + resumo por prazo):

```
CONV SE/CO 370 305 282 255 219 370 319 286
```

Os 3 últimos números são Anual, Trianual, Quinquenal.

## 6. Newave

Submercados anunciados em pares no header da seção, valores depois com ano na primeira coluna:

```
Submercado: SE/CO    Submercado: S
2025 327 362 328 363
```

Cada linha tem 4 valores (Convencional + I50 de 2 submercados).

## 7. TC Com

Estilo tabular simples com prazo na primeira coluna:

```
ANO 250 250 250 250
3   250 250 250 250
5   250 250 250 250
```

## 8. Ultragaz

Anos absolutos por linha, com 2 blocos de submercados na mesma página:

```
Sudeste    Sul
2026 362,10 395,00
2028 ...
2030 ...

Nordeste   Norte
2026 346,80 346,80
...
```

Mapeamento: ano 2026 → Anual, 2028 → Trianual, 2030 → Quinquenal.

## Heurísticas de identificação

O `parse_pdf` faz pré-scan textual para identificar o formato antes de aplicar o parser específico:

| Formato | Keyword identificadora |
|---------|----------------------|
| Matrix | `"CONV SE/CO"` ou `"EI50 SE/CO"` |
| Newave | `"Submercado: SE/CO"` |
| Ultragaz | `"fonte com 50% de desconto"` ou `"ultragaz comercializadora"` |
| Ecom | `"1 ano"` + `"3 anos"` + `"5 anos"` + `"submercados atendidos"` |
| outros | fallback genérico (Cemig, Electra, Engie, TC Com) |

## Adicionando uma nova comercializadora

1. Criar `p_novacomercializadora(res)` no estilo dos parsers existentes
2. Identificar a estratégia de localização do PDF (página direta, S3, HubFS, Wix...)
3. Adicionar entrada no array `COMERCIALIZADORAS` no fim do script
4. Se o formato do PDF for novo, adicionar branch específico em `parse_pdf` com pré-scan
