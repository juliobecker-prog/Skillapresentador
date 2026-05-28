---
name: fron-pptx
description: >
  Cria apresentações em PowerPoint (.pptx) seguindo a identidade visual oficial da Fron&Co.
  Use esta skill SEMPRE que o usuário pedir para criar uma apresentação, slides, deck ou
  qualquer arquivo .pptx — especialmente quando for um planejamento estratégico, diagnóstico,
  proposta comercial, relatório de campanha ou qualquer material para clientes da agência.
  A skill aplica automaticamente: fontes Oswald + Montserrat, paleta de cores vermelha/carvão,
  layouts fixos por tipo de slide e logo da Fron&Co em todas as páginas.
---

# Fron&Co PPTX — Gerador de Apresentações com IDV

Este skill usa o script `scripts/create_presentation.py` para gerar `.pptx` com a identidade
visual da Fron&Co. Nenhuma configuração de design é necessária — tudo já está codificado.

---

## Identidade Visual (IDV) da Fron&Co

### Paleta de Cores
| Token         | Hex       | Uso                                      |
|---------------|-----------|------------------------------------------|
| Red Primary   | `#CF1918` | Títulos principais em slides de conteúdo |
| Red Section   | `#DF2E30` | Título em slides divisores de seção      |
| Charcoal      | `#333030` | Texto corpo, elementos escuros           |
| Dark BG       | `#1C1212` | Fundo dos slides capa / seção / encerramento |
| Card BG       | `#F2F2F2` | Fundo do card de conteúdo               |
| White         | `#FFFFFF` | Texto sobre fundo escuro                 |
| Gray Label    | `#888888` | Rótulos de categoria/seção              |

### Fontes
| Fonte               | Uso                                    |
|---------------------|----------------------------------------|
| Oswald SemiBold     | Títulos grandes, capa, seção, encerramento |
| Oswald Light        | "PLANO / DE" no slide de plano de ação |
| Oswald Regular Bold | Títulos de conteúdo (~39pt)            |
| Montserrat Regular  | Subtítulos, rótulos, corpo de texto    |
| Montserrat SemiBold | Listas de ações, destaque no corpo     |

### Tamanhos Típicos
| Elemento                      | Tamanho  |
|-------------------------------|----------|
| Hero (capa)                   | 78 pt    |
| Divisor de seção              | 60 pt    |
| "PLANO DE AÇÃO" (esquerda)    | 67 pt    |
| Título do slide de conteúdo   | 39 pt    |
| Rótulo de subtítulo           | 16 pt    |
| Corpo / bullets               | 14–15 pt |

---

## Tipos de Slides Disponíveis

### `cover` — Capa
Fundo escuro, texto heroico centralizado.
```json
{"type": "cover", "hero": "GROWTH PLAN", "tagline": "Welcome to your own"}
```

### `section` — Divisor de Seção
Fundo escuro, título em vermelho + subtítulo em branco.
```json
{"type": "section", "title": "DIAGNÓSTICO", "subtitle": "DE MÍDIA PAGA"}
```

### `content` — Conteúdo com Texto Livre
Fundo branco, rótulo + título em vermelho no topo, card cinza com body text.
```json
{
  "type": "content",
  "label": "Diagnóstico de",
  "title": "Mídia Paga - Meta Ads",
  "body": "Texto descritivo aqui. Use \\n para quebras de linha."
}
```

### `bullets` — Lista de Tópicos
Igual ao `content`, mas com uma lista de itens bulleted.
```json
{
  "type": "bullets",
  "label": "Análise de",
  "title": "Pontos de Atenção",
  "items": ["Item 1", "Item 2", "Item 3", "Item 4"]
}
```

### `action_plan` — Plano de Ação
Split: "PLANO DE AÇÃO" à esquerda, lista de ações à direita com marcadores circulares vermelhos. Máximo 5 itens.
```json
{
  "type": "action_plan",
  "items": ["Ação 1", "Ação 2", "Ação 3", "Ação 4", "Ação 5"]
}
```

### `closing` — Encerramento
Fundo escuro, texto centralizado em branco.
```json
{"type": "closing", "text": "OBRIGADO"}
```

---

## Fluxo de Trabalho

### 1. Entender o pedido
Pergunte (ou infira do contexto):
- Qual é o tema/título da apresentação?
- Quem é o cliente?
- Quais seções devem ter? (diagnóstico, plano de ação, entregáveis, etc.)
- Qual é o conteúdo de cada slide?

Se o usuário enviar um briefing, roteiro ou qualquer texto descrevendo os slides, use isso
como base. Se o pedido for vago, proponha uma estrutura e confirme antes de gerar.

### 2. Montar o JSON
Construa o `input.json` com a sequência de slides. Estrutura típica para planejamentos estratégicos:
```
Capa → Seção → [slides de diagnóstico] → Plano de Ação → Seção → ... → Encerramento
```

### 3. Gerar o arquivo
```bash
# Salvar o JSON e gerar o PPTX
python scripts/create_presentation.py input.json output.pptx
```

O script:
- Instala `python-pptx` automaticamente se necessário
- Tenta baixar as fontes Oswald e Montserrat (via curl); se falhar, o PowerPoint
  vai buscar as fontes localmente — certifique-se que estão instaladas no sistema
- Gera o `.pptx` pronto para abrir

### 4. QA Visual

Converter para imagens para inspecionar:
```bash
python /path/to/pptx-skill/scripts/office/soffice.py --headless --convert-to pdf output.pptx
pdftoppm -jpeg -r 150 output.pdf slide
ls slide-*.jpg
```

Inspecione visualmente todos os slides. Problemas comuns a verificar:
- Texto cortado ou transbordando o card
- Título muito longo que sai do slide
- Card com espaço vazio demais (considere adicionar mais conteúdo)

### 5. Entregar
Use `present_files` para entregar o `.pptx` ao usuário.

---

## Regras de Qualidade IDV

**Sempre seguir:**
- Todo slide deve ter o logo "fron&co" no canto — top-right nos slides de conteúdo, top-left nos escuros
- Títulos de conteúdo em Oswald, vermelho `#CF1918`
- Rótulo acima do título em Montserrat, cinza escuro `#333030`, tamanho menor
- Fundo escuro apenas em: capa, divisores de seção, encerramento
- Card de conteúdo em `#F2F2F2` (nunca branco puro)

**Nunca fazer:**
- Slide de conteúdo com fundo preto ou escuro
- Misturar fontes não previstas na IDV
- Omitir o logo em qualquer slide
- Usar cores fora da paleta sem motivo claro

---

## Exemplo Completo

```json
{
  "slides": [
    {"type": "cover", "hero": "GROWTH PLAN", "tagline": "Welcome to your own"},
    {"type": "section", "title": "DIAGNÓSTICO", "subtitle": "DE MÍDIA PAGA"},
    {
      "type": "content",
      "label": "Diagnóstico de",
      "title": "Mídia Paga - Meta Ads",
      "body": "Conta ativa com histórico de 6 meses.\nCampanhas de conversão e tráfego.\nOrçamento médio mensal: R$ 3.000."
    },
    {
      "type": "bullets",
      "label": "Pontos de",
      "title": "Atenção",
      "items": [
        "Pixel sem todos os eventos configurados",
        "Criativos com baixo CTR (< 1%)",
        "Sem campanha de remarketing ativa",
        "Públicos muito amplos sem segmentação"
      ]
    },
    {
      "type": "action_plan",
      "items": [
        "Configurar pixel e eventos de conversão",
        "Criar campanha de remarketing",
        "Produzir novos criativos com teste A/B",
        "Refinar públicos por interesse e lookalike",
        "Revisar orçamento e distribuição CBO/ABO"
      ]
    },
    {"type": "closing", "text": "OBRIGADO"}
  ]
}
```
