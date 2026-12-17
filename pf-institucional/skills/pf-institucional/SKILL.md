---
name: pf-institucional
description: Cria e edita apresentações .pptx INSTITUCIONAIS do Poli Finance (sobre o grupo, não sobre um case) no mestre oficial preto e branco do Unboarding 2027.1 — capa e divisores escuros com linhas, slides brancos com onda lateral, kicker + título com barra vertical, logo e rodapé "Poli Finance (período) | Acadêmico | Research | Financeiro". Use sempre que pedirem apresentação do Poli Finance/PF para empresas, patrocinadores, parceiros, escolas, palestrantes, calouros ou processo seletivo; pitch de parceria; "quem somos"; apresentação de eventos (Finance Talk, PF Convida, Curso de Introdução); onboarding/unboarding do grupo; ou para inserir slides novos num deck que já usa esse mestre. Para cases, equity research, valuation ou competições use pf-deck.
---

# PF Institucional — decks sobre o Poli Finance

**Biblioteca pronta: `scripts/pfinst.py` — importe, não reescreva.** (`sys.path.insert(0, '<pasta da skill>/scripts')`; `from pfinst import *`.)
O mestre (`assets/PF_Institucional_Master.pptx`) é o do Unboarding 2027.1 sem slides: layouts, onda, logo, barra do título e rodapé vêm dele intactos. Fundos dos divisores (`assets/fundo_mercado.jpg`, `fundo_arquitetura.jpg`) são as imagens originais sem o texto, para o título ser editável.
**Leia `scripts/exemplo_institucional.py` antes do primeiro build** — é um deck institucional completo (19 slides) usando todos os componentes.

## Quando usar esta skill × pf-deck
- Sobre o **grupo** (quem somos, atividades, eventos, competições como conquistas, estrutura, equipe, parcerias, onboarding) → **esta skill**.
- Sobre um **case/tese/empresa** (equity research, M&A, valuation, modelo) → `pf-deck`.

## Modos
1. **Deck novo** → `d = Deck(periodo='2027.1')` … `d.save('Nome.pptx')`. `periodo` troca o semestre do rodapé no mestre.
2. **Slides no deck em andamento** (usuário anexou um .pptx que já usa este mestre e pede para continuar/adaptar) → `d = Deck(base='deck_dele.pptx')`, crie **só os slides que faltam**, `d.save('deck_dele_v2.pptx', after=N)` (entram após o slide N; os dele ficam intactos). Antes, liste o que já existe (`slide_text.py` do skill pptx + render) e **não repita** títulos/seções já presentes — ex.: no Unboarding 2027.1 já existem capa "Geral", Board, Senior e Junior Associates e os divisores "O que é o Poli Finance", "Organização Interna", "Acadêmico", "Research", "Financeiro". Se o deck usa divisores em imagem (texto queimado), crie os novos com `d.divisor(...)` no mesmo formato (`sobre='Poli Finance 2027.1'`) e mesmo fundo.
3. **Alterar um slide existente** → skill pptx (XML), mantendo as regras de `references/estilo.md`. Nunca sobrescreva o arquivo do usuário: salve `_v2`.

## Storyline (mostre 1 linha por slide antes de construir)
Público externo padrão: capa → divisor "O que é o Poli Finance" → quem somos (fundação/missão/visão/valores) → números-chave → frentes de atuação e formação → divisor "Atuação Externa" → eventos (Finance Talk, PF Convida, PnM, Curso de Introdução) → divisor "Competições" → resultados → divisor "Organização Interna" → estrutura, trajetória do membro, equipe → parcerias → **proposta/pedido específico do público** (ex.: formatos de parceria, contrapartidas) → encerramento com contatos.
Adapte ao público: patrocinador quer alcance, eventos e contrapartidas; escola quer formação e trajetória; palestrante quer público e histórico do PF Convida.
- **Título = mensagem**, 1 linha, **≤ 40 caracteres** (o placeholder tem ~9,7in a 32pt; título longo quebra com recuo feio). Kicker = nome da seção (ex.: "Atuação Externa: Eventos").
- Um slide, uma mensagem; alterne componentes (cards, números, lista com ícones, linha do tempo, processo, organograma, medalhas, tabela, gráfico, fotos, logos). Não use o mesmo componente em 3 slides seguidos.
- Português, tom institucional, sem gírias internas.
- **Enxuto e visual** (o que o PF corta na revisão): um deck de onboarding fica em ~60 slides, não 90. Junte o que é do mesmo assunto (Board = fotos + cargo + atribuições num slide; trilha acadêmica = cronograma + calendário, sem um slide por leitura/módulo), corte slides de "visão geral" redundantes e listas que repetem o slide anterior. Eventos e competições = **fotos grandes** com legenda curta, quase sem texto.
- Destaque 2–4 **palavras-chave em negrito** por bloco de texto (`**trecho**`), nunca frases inteiras.
- Chamadas à ação (forms, prazos) em `destaque(..., numero=1)` — numeradas em ordem ao longo do deck.
- Datas e nomes do semestre: use só os do usuário/documentos; estimativa vira `[TBD]` em vez de chute.

## Conteúdo (não invente)
Fatos do grupo estão em `references/conteudo.md` (fundação, missão, visão, valores, focos, eventos, palestrantes, resultados de competições, clube, estrutura, parceiros) — **leia antes de escrever texto**. Dado que não está lá nem veio do usuário: `[TBD]` e liste no fim. Nomes/fotos de membros só se o usuário fornecer (ou se estiverem no deck dele). Números com unidade e período.
**Nunca leve para deck externo** o que `conteudo.md` marca como interno (pontos, desligamento, notas, premiações internas, finanças do grupo, "use mas não divulgue").

## Construção
API completa com assinaturas: `references/api.md`. Regras visuais (cores, fontes, grade, o que não fazer): `references/estilo.md`. Resumo:
`capa`, `divisor`, `slide` (kicker+título no mestre), `encerramento`; componentes `cards`, `numeros`, `lista_icones`, `linha_tempo`, `processo`, `organograma`, `estrutura`, `resultados`, `equipe`, `logos`, `logo`, `galeria`, `blocos`, `tabela`, `barras`, `destaque`, `foto_legenda`, `imagem`, `bullets`, `texto`, `fonte`; helpers `grade`, `colunas`, `AREA`, `icone`/`ICONES`.
Imagens do usuário (fotos, logos de parceiros) entram com `imagem`/`equipe`/`logos`; sem arquivo a função desenha placeholder cinza e avisa — liste-os na entrega.
**Dimensões, alinhamento e logos** têm regras próprias em `estilo.md` (seções homônimas) — leia antes de montar slides com fotos ou logos. Em resumo: nada de metade do slide vazia; vizinhos com mesma altura; artes com texto em `modo='conter'`; logos sempre via `logos`/`logo` (limpeza + peso visual), extraídos da imagem embutida do PDF/PPT de origem quando não houver arquivo oficial.

## QA obrigatório (não entregue sem)
1. `d.save()` imprime **AVISO** (título longo, texto estourando, medalhas que não cabem, placeholder) → corrija e regenere.
2. Fontes do preview: instale Montserrat da skill (`mkdir -p ~/.fonts && cp assets/fonts/*.ttf ~/.fonts && fc-cache -f`). Tenorite não existe no Linux; o LibreOffice usa substituta parecida — no PowerPoint do usuário fica certo.
3. Renderize e **olhe cada slide**: `python <skill pptx>/scripts/office/soffice.py --headless --convert-to pdf deck.pptx && pdftoppm -jpeg -r 55 deck.pdf s` → monte folha de contato 3×3 com PIL e veja. Procure: título em 2 linhas, texto cortado, sobreposição, card com vazio grande, número sem unidade, `[TBD]`, logo pixelado/com fundo branco/desproporcional, blocos vizinhos desalinhados.
4. `python <skill pptx>/scripts/office/validate.py deck.pptx` (modo base: `--original deck_dele.pptx`).
5. Entregue o .pptx + lista curta: `[TBD]`, placeholders de imagem, dados a confirmar.
