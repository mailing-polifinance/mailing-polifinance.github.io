# Estilo — mestre PF Institucional (Unboarding 2027.1)

## O que vem do mestre (não recrie, não mova)
- 16:9 (13,333 × 7,5 in), fundo branco.
- **Onda** preta/cinza na borda esquerda (imagem do mestre; avança até ~1,3in no topo, ~0,2in no meio, ~0,9in na base). Conteúdo começa em x = 1,0in.
- **Título**: kicker cinza (50%) itálico Tenorite 20pt em (1,56; 0,25) + título Tenorite **negrito 32pt** preto em (1,56; 0,60), com **barra vertical preta** de 4,5pt em x = 1,41in. Kicker = seção; título = mensagem.
- **Logo** POLI FINANCE preto no canto superior direito; **capacete** no canto inferior direito.
- **Rodapé**: linha preta 1,5pt em y = 7,0in de x = 0,98 a 12,48; texto 14pt "**Poli Finance 2027.1** | Acadêmico | Research | Financeiro" (só o período muda, via `Deck(periodo=…)`).
- Sem número de página (o mestre não exibe).

## Slides escuros (capa, divisores, encerramento)
- Fundo foto P&B full-bleed: `mercado` (prédio + candles; capa e divisores "Poli Finance 2027.1 / Seção") ou `arquitetura` (prédio + curvas; "O que é o Poli Finance" e encerramento).
- Texto branco **Montserrat Regular**: sobretítulo 28pt, título 40pt, centrados; duas linhas brancas finas (1,75pt, pontas esmaecidas) ladeando o título em y ≈ 3,6in, a 0,4in do texto, de x = 0,8 até 12,53.
- Nada de outros elementos nesses slides além de logo branco, subtítulo e contatos.

## Paleta (monocromática — é a identidade do mestre)
| Uso | Hex |
|---|---|
| Títulos, ícones em círculo, destaque, 1º lugar, cabeçalho de tabela | `000000` |
| Corpo de texto | `404040` |
| Kicker, legendas, 2º/3º lugar, fonte | `7F7F7F` |
| Linhas divisórias finas | `D9D9D9` |
| Fundo de cards e blocos | `F2F2F2` |
Não introduza cores de marca nem o azul-marinho do Onboarding 2026.2. Cor só nas fotos e nos logos de terceiros.

## Tipografia nos slides brancos (Tenorite)
Título 32 negrito (placeholder) · cabeçalho de card 16–18 negrito · corpo 13–16 · legendas/rodapé 11–12 · fonte 9 itálico · números-chave 36–40 negrito. Nunca abaixo de 11pt (exceto fonte).

## Motivos visuais (aprovados pelo PF na revisão do Unboarding 2027.1)
- **Blocos arredondados com contorno**: todo card, painel, caixa de texto sob marco/etapa e caixa de destaque é retângulo de **cantos arredondados** (raio padrão do PowerPoint, até ~0,4in), fundo `F2F2F2` e **contorno preto 1pt** (`d.bloco`). Destaque = mesmo formato em preto, sem contorno. Exceções: faixas largas de medalhas e tabelas (retas).
- **Sombra dura** nas fotos, artes e prints: preta, sem desfoque, deslocada 45° para baixo/direita — 6pt em fotos/artes, 3pt em cartões de logo (`d.sombra`; `imagem` já aplica). Fotos de pessoas (Board/Seniors/Time) só com contorno, sem sombra.
- **Trilho preto**: faixa preta horizontal atrás de uma fileira de cards ou fotos, começando no meio do 1º item e sangrando na borda direita, com ~60–65% da altura dos itens (`cards(..., trilho=True)`, `galeria(..., trilho=True)`, `d.trilho`). Use em slides de 1 fileira (quem somos, atividades, acompanhamento, fotos de evento); no máximo ~1 em cada 3 slides para não virar ruído.
- **Selo numerado**: círculo preto com número branco acima de uma chamada à ação (`destaque(..., numero=n)`).
- Ícones monocromáticos brancos em **círculo preto**; um ícone grande ilustrativo (capelo, Drive, escudo, "!") pode ocupar o espaço vazio ao lado de um bloco.
- Fotos e artes **grandes**: ocupe a área; 2–3 fotos por fileira, no máximo 5 artes por fileira.
- Separação por espaço em branco e linhas finas cinza; gaps de 0,3in.

## Dimensões e alinhamento
- Use a área inteira: componentes sem `box` já se centram em `AREA`; com 1 componente só, não o deixe colado no topo com metade do slide vazia — dê `texto` aos chevrons/marcos, aumente `cols`/fontes ou some um `destaque`/foto ao lado.
- Elementos vizinhos dividem topo e base: blocos lado a lado com mesma altura (`blocos`), foto ao lado de lista com a mesma altura da lista, grids pela mesma `grade`.
- Deixe `cards` escolher a fonte (não passe `tam_*`); se `save()` avisar estouro, encurte o texto antes de reduzir a fonte. Mínimo 13pt em card.
- Imagens com texto (posts, artes, prints de jornal): `modo='conter'`, nunca cortadas. Fotos de pessoas/eventos: `cobrir`.
- Legendas centradas sob a imagem, cinza 11pt; nunca flutuando longe dela.

## Logos (o que mais denuncia deck amador)
1. **Fonte**: arquivo oficial do usuário (PNG/SVG com transparência) > imagem **embutida** no PDF/PPT de origem (`page.get_images()` → `doc.extract_image(xref)` + `smask` para a transparência) > recorte renderizado a ≥300 dpi. Nunca print de tela em baixa resolução.
2. **Sempre** por `logos`/`logo`/`logo_limpo`: removem fundo branco, aparam bordas e normalizam o tamanho. Logo pensado para fundo escuro (branco) → `escurecer_branco=True`, ou use a versão escura.
3. **Peso visual igual**, não altura igual: logo largo (wordmark) fica mais baixo, logo quadrado (símbolo) mais alto. A normalização já faz isso — não force `area` diferente por logo.
4. Parede **sem moldura** em fundo branco; para separar grupos (portfólio × pipeline) use `fundo=FUNDO` e um título curto acima de cada painel.
5. Cores originais dos logos de terceiros são permitidas (únicas cores do deck); nada de recolorir, esticar, sombra ou contorno.
6. Confira a folha de contato com zoom nos logos: nenhum pixelado, com caixa branca visível, cortado ou muito menor que os vizinhos.

## Não fazer
- Título em 2 linhas (≤ 40 caracteres) ou título terminado em ponto.
- Barras/faixas coloridas, sublinhado sob título, sombras com desfoque, gradientes (eram do Onboarding antigo). A única sombra é a dura, e a única faixa é o trilho preto.
- Texto que encosta ou passa da borda do bloco arredondado (os cantos comem ~0,15in): mantenha 0,25in de respiro interno. Rótulos curtos (datas "06/05") nunca em círculo menor que o texto — use bloco ou aumente o círculo.
- Texto centralizado em parágrafos longos (centralize só números, rótulos curtos e textos de divisores).
- Conteúdo sobre a onda (x < 1,0in) ou abaixo de y = 6,85in.
- Conteúdo interno do grupo em deck externo (ver `conteudo.md`).
