# API pfinst

Unidades em polegadas. Slide 13,333 × 7,5. `box = (x, y, w, h)`.
`AREA = (1.0, 1.45, 11.48, 5.35)` — área útil dos slides de conteúdo (à direita da onda, abaixo do título, acima do rodapé em y=7,0). Não coloque nada fora dela, exceto `fonte()`.

## Deck
| Chamada | O que faz |
|---|---|
| `Deck(periodo=None, base=None)` | Novo deck do mestre; `periodo='2027.2'` troca o rodapé. `base='x.pptx'` abre deck existente (precisa usar este mestre). |
| `d.save(caminho, after=None)` | Salva; com `base` + `after=N` os slides novos vão para depois do slide N. Imprime avisos. |
| `d.depois_de(n)` | Com `base`: os próximos slides criados entram depois do slide original n (0 = antes do primeiro, `None` = no fim). Pode ser chamado várias vezes para espalhar slides novos pelo deck. |
| `d.avisos` | Lista de avisos acumulados. |

## Slides-base
| Chamada | Uso |
|---|---|
| `d.capa(titulo, sobre='Poli Finance', subtitulo=None, data=None, fundo='mercado')` | Logo branco, sobretítulo + título ladeado por linhas, subtítulo, data/local. |
| `d.divisor(titulo, sobre=None, fundo='mercado'\|'arquitetura')` | Divisor igual ao Unboarding. `sobre='Poli Finance 2027.1'` → formato em 2 linhas (Geral/Acadêmico/…); sem `sobre` → 1 linha ("O que é o Poli Finance", usa `fundo='arquitetura'`). Título ≤ ~28 caracteres. |
| `s = d.slide(kicker, titulo, notas=None)` | Slide de conteúdo do mestre (layout "Title and Content"). Retorna o slide. |
| `d.encerramento(titulo=None, contatos=None, fundo='arquitetura')` | Logo branco central com linhas. `contatos=[('site','polifinance.com.br'), ('linkedin','Poli Finance')]`. |
| `d.notas(s, texto)` | Notas do apresentador. |

## Componentes (todos recebem o slide `s` primeiro)
| Chamada | Quando usar |
|---|---|
| `subtitulo(s, texto)` | Frase de apoio logo abaixo do título (opcional; então comece os componentes em y≈1,95). |
| `cards(s, itens, cols=None, box=AREA, tam_titulo=None, tam_texto=None, altura=None, trilho=False)` | 2–8 blocos paralelos. `itens=[dict(icone='missao', titulo='Missão', texto='…')]` ou `numero='33'` no lugar do ícone. Altura automática (mín. 60% da área), centrado no box; sem tamanhos, a fonte cresce até o maior que cabe sem quebrar palavras. Cards são blocos arredondados com contorno; `trilho=True` põe a faixa preta atrás da fileira. |
| `numeros(s, [(numero, rotulo), …], box=None, tam=40)` | Faixa de 3–5 KPIs; fonte encolhe se o número for largo. Padrão no topo da área com 1,4in de altura. |
| `lista_icones(s, itens, box=AREA)` | 3–5 linhas ícone + título + texto; ótimo à esquerda com foto à direita (`colunas([1.25, 1])`). |
| `linha_tempo(s, [dict(data, titulo, texto=None)], box=None)` | 3–6 marcos (história, trajetória do membro, calendário). |
| `processo(s, [dict(titulo, texto=None)], box=None)` | 3–6 etapas em chevrons (formação, processo seletivo, fluxo de evento). Sem box, o bloco fica centrado na área; dê `texto` (datas, descrição) para não sobrar espaço. |
| `estrutura(s, linhas, grupos=(), box=AREA, tam=18)` | Estrutura em **faixas de blocos** sem conectores, com grupo tracejado e etiqueta (ex.: Board envolvendo Presidência/VP e Células). Faixa = lista de itens ou `dict(itens, largura=0.72, estilo='preto')`; item = `'Rótulo'`, `('Rótulo', peso)` ou `dict(rotulo, peso, estilo)`. Estilos: `preto`, `grafite`, `medio` (cinza 7F7F7F), `cinza` (F2F2F2), `contorno`. Hierarquia = do escuro (topo) ao claro (base). `grupos=[('Board', 0, 1)]`. |
| `organograma(s, [['Board'], ['Presidência','Vice-Presidência'], [...]], box=AREA)` | Estrutura por níveis. |
| `resultados(s, competicao, [(ano, ['1º','3º']), …], box, logo=None, destaque=None)` | Medalhas por ano. box largo (≥6in) = faixa; use `grade(5, 1, gap=0.12)` para 5 competições num slide. box estreito = bloco. |
| `equipe(s, [dict(foto, nome, cargo, itens=None)], cols=None, box=AREA)` | Fotos 3:4 com contorno preto, o maior possível na área. Com `itens` (atribuições): nome acima da foto, cargo em negrito e bullets abaixo — Board num slide só. Até 5 por linha (7 numa linha de Time). |
| `bloco(s, box, preenchimento=FUNDO, contorno=True, sombra=0, raio=None)` | Bloco padrão PF (cantos arredondados, contorno preto 1pt). Use para qualquer painel/caixa feito à mão. |
| `sombra(shape, dist=6)` | Sombra dura PF (preta, sem desfoque, 45°). `imagem` já aplica em fotos com borda. |
| `trilho(s, y, h, x0)` | Faixa preta atrás de uma fileira, de x0 até a borda direita (vai para o fundo da pilha). |
| `selo(s, numero, cx, cy, d=0.42)` | Círculo preto numerado. |
| `logos(s, imagens, cols=5, box=AREA, gap=0.25, moldura=False, area=0.42, fundo=None)` | Parede de logos; item = caminho ou `(caminho_ou_None, 'Nome')` (sem arquivo vira texto). Cada logo é limpo e recebe **peso visual** parecido (área × proporção × densidade de tinta). Padrão **sem moldura**; `moldura='cartao'` põe cada logo num cartão arredondado com sombra de 3pt (2–4 logos de destaque); `fundo=FUNDO` desenha um painel arredondado atrás do grupo (para 2–3 grupos no mesmo slide, cada um com título acima). `area` maior (0,5–0,7) quando há poucos logos em células grandes. |
| `logo(s, caminho, box, area=0.42, alinhar='c', escurecer_branco=False)` | Um logo isolado: fundo branco vira transparente, bordas aparadas, tamanho normalizado. `escurecer_branco=True` para logos feitos para fundo escuro. |
| `logo_limpo(caminho, escurecer_branco=False)` | Só a limpeza (devolve PNG em cache). Ao extrair logos de PDF, prefira a imagem embutida (`doc.extract_image(xref)` + `smask`) ao recorte renderizado: vem em resolução nativa e com transparência. |
| `galeria(s, itens, cols, box=AREA, gap=0.25, borda=True, modo='conter', leg_h=0.32, trilho=False)` | Grade de fotos/artes (posts de evento, capas de livro). Item = caminho ou `(caminho, legenda)`. Em `conter` a imagem aparece inteira, a legenda cola embaixo dela e o conjunto fica centrado na célula — use para artes com texto (não podem ser cortadas). `cobrir` preenche a célula (fotos). `trilho=True` põe a faixa preta atrás de cada fileira. |
| `blocos(s, boxes, specs, tam=15, tam_titulo=17)` | 2–3 blocos cinza lado a lado (título + bullets) com **a mesma altura**, ajustada ao conteúdo e centrada nos boxes. `specs=[(titulo, [itens])]`. Retorna `(y0, altura)` para alinhar uma foto ou destaque ao lado. |
| `tabela(s, cabecalho, linhas, box=AREA, larguras=None, tam=13)` | Tabela nativa; 1ª coluna em negrito. |
| `barras(s, categorias, {serie: valores}, box, destaque=None, formato='0', horizontal=False)` | Gráfico nativo preto/cinza; `destaque=i` pinta a barra i de preto. Deixe o box terminar em y ≤ 6,5 se usar `fonte`. |
| `destaque(s, texto, box, tam=20, autor=None, numero=None)` | Caixa preta arredondada com frase em branco itálico; `numero` põe selo numerado acima (chamadas à ação). |
| `foto_legenda(s, caminho, box, legenda=None)` | Foto com contorno e legenda. |
| `imagem(s, caminho, box, borda=True, modo='cobrir'\|'conter', sombra=None)` | Imagem genérica; com borda ganha sombra dura de 6pt (`sombra=0` tira). Sem arquivo → placeholder. |
| `bullets(s, itens, box=AREA, tam=16)` / `texto(s, box, conteudo, tam=14, …)` | Texto livre; `**trecho**` vira negrito. |
| `fonte(s, texto)` | Nota de fonte em y=6,72. |
| `icone_circulo(s, nome, x, y, d=0.6)` / `retangulo` / `linha` | Primitivas para diagramas manuais. |

## Helpers
- `grade(n, cols, box=AREA, gap=0.3)` → lista de boxes. `colunas([1, 1.4], box=AREA, gap=0.4)` → colunas por peso.
- `icone(nome, branco=False)` → caminho do PNG. `ICONES` → nomes disponíveis:
  academico, alvo, analise, asset, certificado, check, clube, competicoes, contabilidade, conversa, crescimento, curso, dinheiro, email, escola, estrategia, estrela, eventos, excel, extras, ferramenta, financas, foguete, fundacao, globo, ib, ideia, instagram, investimento, linkedin, livro, mapa, matematica, medalha, missao, mulheres, mundo, palestra, parceria, pe, pessoa, pessoas, recrutamento, rede, relogio, research, seta, site, valores, valuation, visao.
- Cores: `PRETO, GRAFITE, TEXTO, CINZA, CINZA_MEDIO, CINZA_CLARO, FUNDO, BRANCO`. Fontes: `FONTE='Tenorite'`, `FONTE_DIV='Montserrat'`.

## Exemplo mínimo
```python
import sys; sys.path.insert(0, '<skill>/scripts')
from pfinst import *
d = Deck(periodo='2027.1')
d.capa('Proposta de Parceria', sobre='Poli Finance', subtitulo='Finance Talk 2027', data='São Paulo · Março de 2027')
d.divisor('O que é o Poli Finance', fundo='arquitetura')
s = d.slide('O que é o Poli Finance', 'Liga de Mercado Financeiro da Poli-USP')
d.cards(s, [dict(icone='fundacao', titulo='Fundação', texto='…'), dict(icone='missao', titulo='Missão', texto='…')])
s = d.slide('Competições', 'Pódio recorrente nas maiores competições')
comp = [('CFA Institute Research Challenge', [(2018, ['1º']), (2019, ['1º']), (2021, ['1º']), (2022, ['1º'])]),
        ('LTS Challenge', [(2024, ['1º', '2º']), (2025, ['1º'])])]
for (nome, res), b in zip(comp, grade(5, 1, gap=0.12)):
    d.resultados(s, nome, res, b)
d.encerramento('Obrigado!', contatos=[('site', 'polifinance.com.br')])
d.save('PF_Parceria_Finance_Talk.pptx')
```
