# PRC Scraper — Energia ACL

Scraper em Python que coleta automaticamente os **Preços de Referência Comparáveis (PRC)** publicados por **10 comercializadoras do mercado livre de energia (ACL)** e exporta um Excel consolidado pronto para análise.

**Redução de tempo**: processo manual de ~30-40 min → execução automatizada em **menos de 5 min**.

> Aplicado em produção numa comercializadora do ACL para monitoramento mensal de mercado. Todas as fontes consultadas são **públicas** e divulgadas pelas próprias comercializadoras como obrigação regulatória.

---

## O que é PRC

O **Preço de Referência Comparável** é um valor que comercializadoras de energia divulgam publicamente, organizadas por:
- **Submercado**: SE/CO, S, NE, N
- **Tipo de energia**: Convencional, Incentivada 50% (I50), Incentivada 100% (I100)
- **Prazo**: Anual, Trianual, Quinquenal

Cada comercializadora pode publicar PRCs em PDF dentro do site (em estruturas e formatos completamente diferentes). Para monitorar o mercado, é necessário consultar todos os PDFs manualmente todo mês — daí a automação.

---

## Comercializadoras cobertas (10)

| # | Comercializadora | Site |
|---|---|---|
| 1 | Cemig | energialivre.cemig.com.br |
| 2 | Ecom | ecomenergia.com.br |
| 3 | Electra | electraenergy.com.br |
| 4 | Engie | engie.com.br |
| 5 | Libra | libraenergia.com.br |
| 6 | Light Com | lightcom.com.br |
| 7 | Matrix | matrixenergia.com |
| 8 | Newave | newaveenergia.com.br |
| 9 | TC Com | tccomercializadora.com.br |
| 10 | Ultragaz | ultragaz.com.br |

---

## Como funciona

```
Para cada comercializadora:
    1. Faz GET na URL da página principal de PRC
    2. Localiza o PDF dinamicamente:
        a) Procura tags <a> com .pdf no href
        b) Calcula score por presença de keywords (prc, preco, referencia, etc.)
        c) Fallback regex: extrai .pdf de qualquer atributo (HubSpot, Wix, S3)
        d) Escolhe o PDF com maior score
    3. Baixa e parseia o PDF com pdfplumber
    4. Aplica parser específico do formato (8 formatos distintos identificados)
    5. Preenche struct PRC com submercados × tipos × prazos
    6. Captura data de atualização do PDF

Consolidação:
    7. Exporta Excel formatado (header com cores, blocos por tipo,
       merge de células, log de extração em aba separada)
```

### Por que não Selenium?

Todas as 10 fontes servem PDFs estaticamente. **`requests` + `BeautifulSoup` resolvem tudo**, e o resultado é:
- 100x mais rápido que Selenium
- Sem dependência de driver / browser
- Sem flakiness de timing

### Robustez

- **Resolução dinâmica de PDF**: o link específico muda mês a mês (vira `PRC_2024_12.pdf`, `PRC_2025_01.pdf` etc.). O score por keywords sobrevive a essa mudança.
- **Fallback SSL**: se a verificação falha, tenta com `verify=False`.
- **Parsers específicos por formato**: cada PDF tem um layout. O código identifica o formato via pré-scan e aplica o parser certo.
- **Saída tolerante a falhas**: comercializadora que falha vira "erro" na aba de log, não derruba o run inteiro.

---

## Estrutura

```
prc-energia-acl/
├── README.md
├── requirements.txt
├── LICENSE
├── src/
│   └── prc_scraper.py    # Script único — auto-instala dependências, gera Excel
└── docs/
    └── formatos_pdf.md   # Catálogo dos 8 formatos de PDF identificados
```

## Como rodar

```bash
# Mês atual:
python src/prc_scraper.py

# Mês específico (afeta apenas o nome do arquivo de saída):
python src/prc_scraper.py --mes 2026-04

# Verbose:
python src/prc_scraper.py -v
```

O script auto-instala dependências (`requests`, `beautifulsoup4`, `openpyxl`, `pdfplumber`) na primeira execução. Saída em `./resultados/PRC_Consolidado_YYYY-MM.xlsx`.

## Saída

O Excel gerado contém duas abas:

1. **PRC Consolidado** — tabela `comercializadora × submercado × (tipo, prazo)` formatada com:
   - Headers com blocos coloridos por tipo (Convencional / I50 / I100)
   - Merge de células de comercializadora e data
   - Valores em R$/MWh
   - Coluna de data de atualização do PDF

2. **Log de Extração** — uma linha por comercializadora:
   - Status (OK / Aviso / Erro)
   - Detalhe do erro/aviso
   - Quantidade de valores extraídos (de máximo 36 = 4 submercados × 9 combinações tipo+prazo)

## Decisões de design

- **Dataclass `PRC`** com inicialização auto-zerada: facilita "preencho o que consegui, deixo 0 onde não consegui" e reporta com `count()` quantos valores válidos extraí.
- **Funções de fetch isoladas** com fallback SSL: mercado brasileiro tem certificados frequentemente desatualizados, especialmente em servidores corporativos antigos.
- **Score por keywords**: alternativa pragmática a um classificador ML — funciona porque os arquivos de PRC sempre têm "prc"/"preco"/"referencia" no nome ou no link.
- **Sem cache**: download é rápido o suficiente e usar cache cria risco de servir PDF antigo quando a comercializadora atualizou.

---

## Limitações conhecidas

- **Não trata 100% dos formatos**: se uma comercializadora muda radicalmente o formato do PDF, o parser pode precisar de calibração. O código está organizado pra que adicionar um parser novo seja trabalho de ~30 linhas.
- **Não roda atrás de paywall ou login**: todas as 10 fontes são públicas. Comercializadoras que escondam o PRC atrás de auth não são suportadas.
- **PRCs em JavaScript dinâmico**: alguns sites (Wix, sobretudo) carregam o PDF via JS. Quando o PDF não aparece no HTML inicial, o fallback regex pega na maioria dos casos, mas casos raros precisariam de browser headless.

---

## Sobre o autor

Analista de dados/energia em comercializadora do ACL. Esta ferramenta é usada em produção para monitoramento mensal de mercado. Dados coletados são públicos (obrigação regulatória das comercializadoras).

## Licença

MIT.
