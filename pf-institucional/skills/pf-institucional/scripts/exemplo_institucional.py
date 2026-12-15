"""Deck institucional de exemplo — usa todos os componentes do pfinst com o conteúdo de references/conteudo.md.
Rodar:  python exemplo_institucional.py saida.pptx [pasta_de_fotos_do_board]
Leia este arquivo antes do primeiro build: ele mostra o storyline padrão e a chamada de cada componente."""
import glob
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pfinst import *  # noqa

saida = sys.argv[1] if len(sys.argv) > 1 else 'PF_Institucional_exemplo.pptx'
fotos = sorted(glob.glob(os.path.join(sys.argv[2], '*'))) if len(sys.argv) > 2 else []

d = Deck(periodo='2027.1')

# 1. Capa ---------------------------------------------------------------------------------------------
d.capa('Apresentação Institucional', sobre='Poli Finance',
       subtitulo='Liga de Mercado Financeiro da Escola Politécnica da USP', data='São Paulo · Dezembro de 2026')

# 2. Quem somos ---------------------------------------------------------------------------------------
d.divisor('O que é o Poli Finance', fundo='arquitetura')

s = d.slide('O que é o Poli Finance', 'Liga de Mercado Financeiro da Poli-USP')
d.cards(s, [
    dict(icone='fundacao', titulo='Fundação', texto='Surgiu em 2012, a partir da ideia de alguns politécnicos de aproximar o mercado financeiro dos alunos da Poli.'),
    dict(icone='missao', titulo='Missão', texto='Alavancar membros para que sejam expoentes no mercado financeiro e mentores da comunidade politécnica.'),
    dict(icone='visao', titulo='Visão', texto='Ser top-of-mind como centro de formação universitário e um núcleo de politécnicos de excelência no mercado financeiro.'),
    dict(icone='valores', titulo='Valores', texto='Sentimento de Dono, Meritocracia, Proatividade, Perseverança, Liderança, Transparência e Excelência.'),
], cols=4)

s = d.slide('O que é o Poli Finance', 'Uma década formando talentos')
d.numeros(s, [('2012', 'ano de fundação'), ('33', 'pódios em competições de finanças'),
              ('14', 'vitórias em competições'), ('R$ 300 mil', 'investidos no clube de investimentos')],
          box=(AREA[0], 1.75, AREA[2], 1.3))
d.destaque(s, 'Alavancar membros para que sejam expoentes no mercado financeiro e mentores da comunidade politécnica.',
           (AREA[0], 3.75, AREA[2], 1.9), tam=22, autor='Missão do Poli Finance')
d.fonte(s, 'Fonte: Poli Finance, resultados de 2017 a 2025.')

s = d.slide('O que é o Poli Finance', 'Quatro frentes de atuação')
d.lista_icones(s, [
    dict(icone='asset', titulo='Asset Management', texto='Teses de investimento, cartas de gestores e acompanhamento de carteira no clube de investimentos.'),
    dict(icone='ib', titulo='Investment Banking', texto='Valuation, M&A e estruturação — base dos cases e das células de estudo.'),
    dict(icone='research', titulo='Equity Research', texto='Relatórios setoriais e de empresas, treinados para competições como o CFA Research Challenge.'),
    dict(icone='pe', titulo='Private Equity', texto='Cases de PE e Special Situations nas células de estudo.'),
], box=colunas([1.25, 1])[0])
d.imagem(s, None, colunas([1.25, 1])[1])  # foto do grupo / evento

s = d.slide('O que é o Poli Finance', 'Formação técnica em cinco blocos')
d.processo(s, [dict(titulo='Matemática Financeira', texto='Juros, fluxos de caixa e suas aplicações'),
               dict(titulo='Contabilidade', texto='Balanço, DRE e DFC'),
               dict(titulo='Estratégia', texto='Análise setorial e competitiva'),
               dict(titulo='Finanças Corporativas', texto='Estrutura de capital e custo de capital'),
               dict(titulo='Valuation', texto='DCF (CAPM, FCFF, FCFE) e múltiplos')])

# 3. Atuação externa ----------------------------------------------------------------------------------
d.divisor('Atuação Externa', sobre='Poli Finance 2027.1')

s = d.slide('Atuação Externa', 'O mercado financeiro dentro da Poli')
d.cards(s, [
    dict(icone='recrutamento', titulo='Finance Talk', texto='Feira de recrutamento que traz o mercado financeiro para o universo acadêmico.'),
    dict(icone='palestra', titulo='Poli Finance Convida', texto='Grandes nomes do mercado palestrando na Poli para a comunidade politécnica.'),
    dict(icone='mulheres', titulo='Politécnicas no Mercado', texto='Treinamento e aproximação ao mercado para alunas da Poli: 40 participantes de 10 engenharias.'),
    dict(icone='curso', titulo='Curso de Introdução', texto='Curso aberto de introdução ao mercado financeiro, principal vínculo do PF com a Poli.'),
    dict(icone='pe', titulo='In-Companies Abertos', texto='Visitas e apresentações de gestoras e bancos abertas à comunidade.'),
    dict(icone='escola', titulo='PF vai às Escolas', texto='Conversas sobre mercado financeiro com alunos do ensino médio.'),
], cols=3)

s = d.slide('Atuação Externa: Eventos', 'Poli Finance Convida')
c1, c2 = colunas([1, 1.3])
d.destaque(s, 'Projeto que organiza grandes eventos para a comunidade politécnica e outros interessados, trazendo grandes nomes para palestrar na Poli.', c1, tam=18)
d.texto(s, (c2[0], c2[1], c2[2], 0.4), 'Já passaram pelo Poli Finance Convida', tam=16, negrito=True, cor=PRETO)
nomes = ['José Olympio Pereira', 'Roberto Setúbal', 'Luís Stuhlberger', 'Candido Bracher', 'Ilan Goldfajn', 'João Braga',
         'João Amoêdo', 'Florian Bartunek', 'Alessandro Zema', 'Zeina Latif', 'Andrea Pinheiro', 'Rubens Ometto',
         'Aswath Damodaran', 'Sergio Rial', 'Roberto Sallouti']
a, b = colunas([1, 1], box=(c2[0], c2[1] + 0.6, c2[2], c2[3] - 0.6), gap=0.3)
d.bullets(s, nomes[:8], a, tam=15)
d.bullets(s, nomes[8:], b, tam=15)

# 4. Competições --------------------------------------------------------------------------------------
d.divisor('Competições', sobre='Poli Finance 2027.1')

s = d.slide('Competições', 'Pódio recorrente nas maiores competições')
comp = [('CFA Institute Research Challenge', [(2018, ['1º']), (2019, ['1º']), (2021, ['1º']), (2022, ['1º']), (2023, ['3º']), (2025, ['2º'])], 'Campeão das Américas em 2020'),
        ('LTS Challenge', [(2019, ['1º', '2º', '3º']), (2020, ['1º', '3º']), (2021, ['1º', '4º']), (2022, ['2º']), (2024, ['1º', '2º']), (2025, ['1º'])], None),
        ('Constellation Challenge', [(2018, ['1º']), (2019, ['2º']), (2020, ['2º']), (2021, ['2º']), (2022, ['2º']), (2024, ['1º']), (2025, ['1º'])], 'Bicampeão em 2024 e 2025'),
        ('igc Challenge', [(2019, ['1º', '3º']), (2020, ['2º']), (2021, ['2º']), (2025, ['3º'])], None),
        ('BTG Pactual Experience', [(2017, ['1º', '2º']), (2018, ['3º']), (2021, ['2º']), (2022, ['2º'])], None)]
for (nome, res, dest), b in zip(comp, grade(5, 1, gap=0.12)):
    d.resultados(s, nome, res, b, destaque=dest)

s = d.slide('Competições', 'Pódios por competição (2017–2025)')
d.barras(s, ['LTS', 'Constellation', 'CFA Research', 'igc', 'BTG Experience'], {'Pódios': [10, 7, 6, 5, 5]},
         box=(AREA[0], AREA[1], 6.6, 5.0), destaque=0)
d.cards(s, [dict(numero='33', titulo='pódios', texto='em cinco competições de finanças desde 2017'),
            dict(numero='14', titulo='vitórias', texto='incluindo 4 títulos brasileiros do CFA Research Challenge')],
        cols=1, box=(AREA[0] + 7.0, AREA[1], AREA[2] - 7.0, 5.0))
d.fonte(s, 'Fonte: Poli Finance. Pódio = 1º a 3º lugar.')

# 5. Organização --------------------------------------------------------------------------------------
d.divisor('Organização Interna', sobre='Poli Finance 2027.1')

s = d.slide('Organização Interna', 'Estrutura do Poli Finance')
d.organograma(s, [['Board'], ['Presidência', 'Vice-Presidência'],
                  ['Acadêmico', 'Research', 'Financeiro'],
                  ['Célula de M&A', 'Célula de Asset', 'Célula de PE/SS', 'Book Club']])

s = d.slide('Organização Interna', 'A trajetória de um membro')
d.linha_tempo(s, [dict(data='Entrada', titulo='Processo Seletivo', texto='Cases, entrevistas e dinâmicas'),
                  dict(data='6 meses', titulo='Junior Associate', texto='Acadêmico, Case de Férias, Excel, leituras e Desafio PF'),
                  dict(data='Desafio PF', titulo='Research', texto='Primeiro relatório completo de uma empresa real'),
                  dict(data='Senior', titulo='Senior Associate', texto='Competições, células de estudo e mentoria de juniors'),
                  dict(data='Board', titulo='Diretoria', texto='Presidência, Vice-Presidência e Diretorias')])

s = d.slide('Organização Interna', 'Trilha acadêmica dos novos membros')
d.tabela(s, ['Módulo', 'Tema', 'Aulas', 'Avaliação'], [
    ['M1', 'Investimentos', 'Introdução ao Mercado, Renda Fixa, Renda Variável', 'Teste'],
    ['M2', 'Matemática Financeira', 'Juros, Fluxos de Caixa, Aplicações', '1ª prova'],
    ['M3', 'Contabilidade', 'BP, DRE, DFC + aprofundamento', 'Trabalho + 2ª prova'],
    ['M4', 'Valuation – DCF', 'CAPM, FCFF e FCFE', 'Trabalho + 3ª prova'],
    ['M5', 'Valuation – Múltiplos', 'Introdução e aplicações', 'Trabalho + 4ª prova'],
], larguras=[0.7, 1.6, 3.2, 1.6], box=(AREA[0], 1.7, AREA[2], 3.2))

s = d.slide('Equipe', 'Board 2027.1')
cargos = ['Presidente', 'Vice-Presidente', 'Diretor Acadêmico', 'Diretor de Research', 'Diretor Financeiro']
d.equipe(s, [dict(foto=(fotos[i] if i < len(fotos) else None), nome='[Nome]', cargo=c) for i, c in enumerate(cargos)],
         box=(AREA[0], 1.55, AREA[2], 3.6))

s = d.slide('Parcerias', 'Empresas que já estiveram conosco')
d.logos(s, [(None, n) for n in ['Patria', 'Constellation', 'Bradesco BBI', 'Lumina', 'Aster Capital', 'General Atlantic',
                                'igc', 'BTG Pactual', 'J.P. Morgan', 'Fortezza', 'Lazard', 'Alaska', 'Verde',
                                'Brasil Capital', 'Bank of America', 'Guepardo', 'Indie Capital', 'Goldman Sachs',
                                'Brookfield', 'LTS Investments']], cols=5)

# 6. Encerramento -------------------------------------------------------------------------------------
d.encerramento('Obrigado!', contatos=[('site', 'polifinance.com.br'), ('linkedin', 'Poli Finance')])

d.save(saida)
