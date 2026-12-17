"""pfinst — slides institucionais do Poli Finance no mestre oficial (Unboarding 2027.1).

Uso:
    import sys; sys.path.insert(0, '<pasta da skill>/scripts')
    from pfinst import *
    d = Deck(periodo='2027.1')                  # deck novo a partir do mestre
    d.capa('Apresentação Institucional', sobre='Poli Finance', subtitulo='...', data='Dezembro 2026')
    d.divisor('O que é o Poli Finance')
    s = d.slide('O que é o Poli Finance', 'Liga de Mercado Financeiro da Poli-USP')
    d.cards(s, [dict(icone='fundacao', titulo='Fundação', texto='...'), ...])
    d.save('saida.pptx')

Deck em andamento:  d = Deck(base='deck_do_usuario.pptx'); ...; d.save('deck_v2.pptx', after=N)
"""
import copy
import os
import re
import warnings

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

AQUI = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.normpath(os.path.join(AQUI, '..', 'assets'))
MASTER = os.path.join(ASSETS, 'PF_Institucional_Master.pptx')

# ---------------------------------------------------------------- identidade
PRETO = '000000'
GRAFITE = '262626'
TEXTO = '404040'        # corpo de texto secundário
CINZA = '7F7F7F'        # = kicker do mestre (tx1 50%)
CINZA_MEDIO = 'BFBFBF'
CINZA_CLARO = 'D9D9D9'
FUNDO = 'F2F2F2'        # preenchimento de cards
BRANCO = 'FFFFFF'

FONTE = 'Tenorite'      # corpo / títulos dos slides de conteúdo (definida no mestre)
FONTE_DIV = 'Montserrat'  # capa, divisores e encerramento (igual às imagens originais)

SLIDE_W, SLIDE_H = 13.333, 7.5
# área útil dos slides de conteúdo (à direita da onda, abaixo do título, acima do rodapé)
AREA = (1.0, 1.45, 11.48, 5.35)  # x, y, w, h em polegadas
LINHA_DIV_Y = 3.60               # altura das linhas dos divisores

FUNDOS = {
    'mercado': os.path.join(ASSETS, 'fundo_mercado.jpg'),        # prédio + gráfico de candles
    'arquitetura': os.path.join(ASSETS, 'fundo_arquitetura.jpg'),  # prédio + curvas arquitetônicas
}
LOGO_PRETO = os.path.join(ASSETS, 'logo_preto.png')
LOGO_BRANCO = os.path.join(ASSETS, 'logo_branco.png')
LOGO_RATIO = 224 / 460

__all__ = ['Deck', 'logo_limpo', 'icone', 'ICONES', 'AREA', 'PRETO', 'GRAFITE', 'TEXTO', 'CINZA', 'CINZA_MEDIO',
           'CINZA_CLARO', 'FUNDO', 'BRANCO', 'FONTE', 'FONTE_DIV', 'grade', 'colunas']


def _rgb(h):
    return RGBColor.from_string(h)


def icone(nome, branco=False):
    """Caminho do ícone PNG (monocromático) do kit. Lista em ICONES."""
    p = os.path.join(ASSETS, 'icons', f"{nome}{'_branco' if branco else ''}.png")
    if not os.path.exists(p):
        raise ValueError(f"ícone '{nome}' não existe. Disponíveis: {', '.join(ICONES)}")
    return p


ICONES = sorted(f[:-4] for f in os.listdir(os.path.join(ASSETS, 'icons')) if not f.endswith('_branco.png'))


def grade(n, cols, box=AREA, gap=0.3, row_gap=None):
    """Divide box em n células (cols colunas). Retorna lista de (x, y, w, h)."""
    x, y, w, h = box
    rows = (n + cols - 1) // cols
    rg = gap if row_gap is None else row_gap
    cw = (w - gap * (cols - 1)) / cols
    ch = (h - rg * (rows - 1)) / rows
    return [(x + (i % cols) * (cw + gap), y + (i // cols) * (ch + rg), cw, ch) for i in range(n)]


def colunas(pesos, box=AREA, gap=0.4):
    """Divide box horizontalmente segundo pesos, ex.: colunas([1, 1.4])."""
    x, y, w, h = box
    tot = sum(pesos)
    livre = w - gap * (len(pesos) - 1)
    out, cx = [], x
    for p in pesos:
        cw = livre * p / tot
        out.append((cx, y, cw, h))
        cx += cw + gap
    return out


# ---------------------------------------------------------------- medição de texto
_FONT_CACHE = {}


def _largura(texto, pt, bold=False, fonte=FONTE):
    """Largura estimada em polegadas. Montserrat é medida com a fonte embarcada; Tenorite por heurística."""
    if fonte == FONTE_DIV:
        try:
            from PIL import ImageFont
            key = bold
            if key not in _FONT_CACHE:
                f = os.path.join(ASSETS, 'fonts', 'Montserrat-Bold.ttf' if bold else 'Montserrat-Regular.ttf')
                _FONT_CACHE[key] = ImageFont.truetype(f, 1000)
            return _FONT_CACHE[key].getlength(texto) / 1000 * pt / 72
        except Exception:
            pass
    fator = 0.53 if bold else 0.50
    return len(texto) * pt * fator / 72


def _cabe(texto, pt, w, h, bold=False, entrelinha=1.15):
    """True se o texto (aprox.) cabe na caixa w x h (polegadas)."""
    if not texto:
        return True
    linhas = 0
    for par in str(texto).split('\n'):
        larg = _largura(re.sub(r'\*\*', '', par), pt, bold)
        linhas += max(1, int(larg / max(w - 0.05, 0.1)) + (1 if larg % max(w - 0.05, 0.1) > 0 else 0)) if par else 1
    return linhas * pt * entrelinha / 72 <= h + 0.02


_CACHE_LOGOS = {}


def logo_limpo(caminho, escurecer_branco=False):
    """Logo pronto para slide: fundo branco/quase branco vira transparente, bordas vazias são aparadas
    e logos pequenos são ampliados (LANCZOS). escurecer_branco=True pinta o texto branco de grafite
    (para logos feitos para fundo escuro). Devolve o caminho de um PNG em cache."""
    chave = (caminho, escurecer_branco)
    if chave in _CACHE_LOGOS:
        return _CACHE_LOGOS[chave]
    import tempfile
    import numpy as np
    from PIL import Image
    im = Image.open(caminho).convert('RGBA')
    a = np.array(im).astype(np.float32)
    rgb, al = a[..., :3], a[..., 3]
    if escurecer_branco:
        claro = (rgb.min(axis=2) > 200) & (al > 0)
        rgb[claro] = [38, 38, 38]
    else:
        cantos = np.concatenate([rgb[:3, :3].reshape(-1, 3), rgb[:3, -3:].reshape(-1, 3),
                                 rgb[-3:, :3].reshape(-1, 3), rgb[-3:, -3:].reshape(-1, 3)])
        opacos = np.concatenate([al[:3, :3].ravel(), al[:3, -3:].ravel(), al[-3:, :3].ravel(), al[-3:, -3:].ravel()])
        if (opacos > 200).mean() > 0.5 and cantos.min(axis=1).mean() > 225:   # fundo branco sólido
            m = rgb.min(axis=2)
            al = np.minimum(al, np.clip((255 - m) * (255 / 30), 0, 255))      # 225–255 → rampa suave
    a[..., :3], a[..., 3] = rgb, al
    im = Image.fromarray(a.clip(0, 255).astype('uint8'), 'RGBA')
    bb = im.getchannel('A').point(lambda v: 255 if v > 12 else 0).getbbox()
    if bb:
        im = im.crop(bb)
    if max(im.size) < 900:
        f = 900 / max(im.size)
        im = im.resize((round(im.width * f), round(im.height * f)), Image.LANCZOS)
    fd, out = tempfile.mkstemp(suffix='.png', prefix='pflogo_')
    os.close(fd)
    im.save(out)
    _CACHE_LOGOS[chave] = out
    return out


def _densidade_logo(caminho):
    """Fração de pixels com tinta no logo aparado (0–1): logos 'cheios' (itaú, WEG) pesam mais que logos de traço fino."""
    from PIL import Image
    with Image.open(caminho) as im:
        a = im.getchannel('A').resize((120, max(1, round(120 * im.height / im.width))))
    px = list(a.getdata())
    return sum(1 for v in px if v > 60) / max(1, len(px))


def _caixa_logo(iw, ih, w, h, area=0.42, densidade=0.35):
    """Tamanho de um logo dentro de (w, h) com peso visual parecido entre formatos diferentes.
    Altura ~ proporção^-0.4 (quadrados não estouram, logos longos não somem) e ajuste pela densidade de tinta."""
    r = iw / ih
    lh = 0.95 * h * (area / 0.42) ** 0.5 * r ** -0.4
    lh *= min(1.15, max(0.85, (0.35 / max(densidade, 0.05)) ** 0.25))
    lw = r * lh
    esc = min(1.0, w / lw, h / lh)
    return lw * esc, lh * esc


class Deck:
    def __init__(self, periodo=None, base=None):
        """periodo: troca o '2027.1' do rodapé do mestre (ex.: '2027.2'). base: .pptx em andamento."""
        self.prs = Presentation(base or MASTER)
        self._n_inicial = len(self.prs.slides)
        self.avisos = []
        self._ancora = None
        self._novos = []   # (sldId, âncora)
        self._lay_conteudo = self._layout('Title and Content')
        self._lay_branco = self._layout('Blank')
        if periodo:
            self._trocar_periodo(periodo)

    # ------------------------------------------------------------ infraestrutura
    def _layout(self, nome):
        for lay in self.prs.slide_layouts:
            if lay.name == nome:
                return lay
        raise ValueError(f"layout '{nome}' não encontrado: o .pptx não usa o mestre PF Institucional")

    def _trocar_periodo(self, periodo):
        for master in self.prs.slide_masters:
            for shp in master.shapes:
                if shp.has_text_frame:
                    for p in shp.text_frame.paragraphs:
                        for r in p.runs:
                            if r.text.startswith('Poli Finance '):
                                r.text = f'Poli Finance {periodo} '

    def _aviso(self, msg):
        self.avisos.append(msg)
        warnings.warn(msg)

    def _novo(self, layout):
        sl = self.prs.slides.add_slide(layout)
        self._novos.append((self.prs.slides._sldIdLst[-1], self._ancora))
        return sl

    def depois_de(self, n):
        """Modo base: os próximos slides criados entram logo após o slide n do deck ORIGINAL
        (numeração 1-based do arquivo aberto; 0 = antes do primeiro). None = no fim."""
        self._ancora = n

    # ------------------------------------------------------------ primitivas
    def texto(self, s, box, conteudo, tam=14, cor=TEXTO, negrito=False, italico=False, alinhar='l',
              ancora='t', fonte=FONTE, entrelinha=1.1, espaco=4, bullets=False, nome=None, checar=True):
        """Caixa de texto. conteudo: str (\\n separa parágrafos; **trecho** vira negrito) ou lista de str.
        bullets=True põe marcador '•' em cada parágrafo."""
        x, y, w, h = box
        pars = conteudo if isinstance(conteudo, (list, tuple)) else str(conteudo).split('\n')
        tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        if nome:
            tb.name = nome
        tf = tb.text_frame
        tf.word_wrap = True
        for m in ('margin_left', 'margin_right', 'margin_top', 'margin_bottom'):
            setattr(tf, m, 0)
        tf.vertical_anchor = {'t': MSO_ANCHOR.TOP, 'm': MSO_ANCHOR.MIDDLE, 'b': MSO_ANCHOR.BOTTOM}[ancora]
        for i, par in enumerate(pars):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = {'l': PP_ALIGN.LEFT, 'c': PP_ALIGN.CENTER, 'r': PP_ALIGN.RIGHT}[alinhar]
            p.line_spacing = entrelinha
            if i:
                p.space_before = Pt(espaco)
            if bullets:
                self._bullet(p, tam)
            partes = re.split(r'(\*\*.+?\*\*)', str(par))
            for parte in partes:
                if not parte:
                    continue
                b = parte.startswith('**') and parte.endswith('**')
                r = p.add_run()
                r.text = parte[2:-2] if b else parte
                f = r.font
                f.size = Pt(tam)
                f.name = fonte
                f.bold = negrito or b
                f.italic = italico
                f.color.rgb = _rgb(PRETO if (b and cor == TEXTO) else cor)
        if checar:
            alvo_w = w - (0.25 if bullets else 0)
            if not _cabe('\n'.join(map(str, pars)), tam, alvo_w, h, negrito):
                self._aviso(f"AVISO texto pode estourar ({w:.2f}x{h:.2f}in, {tam}pt): '{str(pars[0])[:50]}…'")
        return tb

    @staticmethod
    def _bullet(p, tam):
        pPr = p._p.get_or_add_pPr()
        pPr.set('marL', str(int(Emu(Inches(0.22)))))
        pPr.set('indent', str(-int(Emu(Inches(0.22)))))
        for tag in ('a:buFont', 'a:buChar', 'a:buNone'):
            for el in pPr.findall(qn(tag)):
                pPr.remove(el)
        buf = etree.SubElement(pPr, qn('a:buFont'))
        buf.set('typeface', 'Arial')
        buc = etree.SubElement(pPr, qn('a:buChar'))
        buc.set('char', '•')

    def retangulo(self, s, box, preenchimento=FUNDO, borda=None, espessura=0.75, forma=MSO_SHAPE.RECTANGLE, nome=None):
        x, y, w, h = box
        r = s.shapes.add_shape(forma, Inches(x), Inches(y), Inches(w), Inches(h))
        if nome:
            r.name = nome
        if preenchimento:
            r.fill.solid()
            r.fill.fore_color.rgb = _rgb(preenchimento)
        else:
            r.fill.background()
        if borda:
            r.line.color.rgb = _rgb(borda)
            r.line.width = Pt(espessura)
        else:
            r.line.fill.background()
        r.shadow.inherit = False
        if r.has_text_frame:
            r.text_frame.text = ''
        return r

    @staticmethod
    def sombra(shape, dist=6):
        """Sombra dura do padrão PF: deslocada 45° para baixo/direita, preta, sem desfoque (dist em pt).
        Fotos/artes 5–6pt; cartões de logo 3pt."""
        from lxml import etree
        from pptx.oxml.ns import qn
        spPr = shape._element.spPr
        for e in spPr.findall(qn('a:effectLst')):
            spPr.remove(e)
        eff = etree.SubElement(spPr, qn('a:effectLst'))
        sh = etree.SubElement(eff, qn('a:outerShdw'), dist=str(int(dist * 12700)), dir='2700000', algn='tl',
                              rotWithShape='0')
        etree.SubElement(sh, qn('a:prstClr'), val='black')
        # effectLst precisa vir depois de ln: reordena
        ln = spPr.find(qn('a:ln'))
        if ln is not None and list(spPr).index(eff) < list(spPr).index(ln):
            spPr.remove(eff); ln.addnext(eff)
        return shape

    def bloco(self, s, box, preenchimento=FUNDO, contorno=True, sombra=0, raio=None):
        """Bloco padrão PF: retângulo de cantos arredondados, cinza-claro, contorno preto fino (1pt).
        Base de cards, painéis, caixas de texto sob marcos e cartões de logo. sombra=pt (0 = sem).
        raio: fração do lado menor; padrão = o do PowerPoint (0,167) limitado a 0,4in de raio."""
        r = self.retangulo(s, box, preenchimento=preenchimento, borda=PRETO if contorno else None, espessura=1,
                           forma=MSO_SHAPE.ROUNDED_RECTANGLE)
        x, y, w, h = box
        r.adjustments[0] = raio if raio is not None else min(0.167, 0.4 / max(min(w, h), 0.01))
        if sombra:
            self.sombra(r, sombra)
        return r

    def trilho(self, s, y, h, x0):
        """Faixa preta atrás de uma fileira de cards/fotos, de x0 até sangrar na borda direita do slide.
        Vai para o fundo da pilha. Use y/h = centro da fileira com ~65% da altura dos itens; x0 = meio do 1º item."""
        r = self.retangulo(s, (x0, y, SLIDE_W - x0 + 0.01, h), preenchimento=PRETO, nome='Trilho')
        tree = s.shapes._spTree
        tree.remove(r._element)
        tree.insert(2, r._element)
        return r

    def selo(self, s, numero, cx, cy, d=0.42, tam=13):
        """Círculo preto com número branco (tarefas numeradas: '1', '2'…), centrado em (cx, cy)."""
        self.retangulo(s, (cx - d / 2, cy - d / 2, d, d), preenchimento=PRETO, forma=MSO_SHAPE.OVAL)
        self.texto(s, (cx - d / 2 - 0.1, cy - d / 2, d + 0.2, d), str(numero), tam=tam, negrito=True, cor=BRANCO,
                   alinhar='c', ancora='m', checar=False)

    def linha(self, s, x1, y1, x2, y2, cor=PRETO, espessura=1.5, tracejada=False):
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        c.line.color.rgb = _rgb(cor)
        c.line.width = Pt(espessura)
        if tracejada:
            c.line.dash_style = 4  # dash
        return c

    def imagem(self, s, caminho, box, borda=True, modo='cobrir', nome=None, sombra=None):
        """Imagem dentro de box. modo='cobrir' (recorta p/ preencher) ou 'conter' (encaixa inteira).
        borda=True: contorno preto fino + sombra dura de 6pt (padrão PF para fotos e artes); sombra=0 tira a
        sombra (fotos de pessoas, ícones). Sem arquivo → placeholder cinza."""
        x, y, w, h = box
        if not caminho or not os.path.exists(caminho):
            r = self.retangulo(s, box, preenchimento=FUNDO, borda=CINZA_MEDIO, espessura=0.75)
            r.name = nome or 'PLACEHOLDER imagem'
            self.texto(s, box, f"[{os.path.basename(caminho) if caminho else 'imagem'}]", tam=11, cor=CINZA,
                       alinhar='c', ancora='m', checar=False)
            self._aviso(f"placeholder de imagem: {caminho}")
            return r
        from PIL import Image
        with Image.open(caminho) as im:
            iw, ih = im.size
        if modo == 'conter':
            esc = min(w / iw, h / ih)
            pw, ph = iw * esc, ih * esc
            pic = s.shapes.add_picture(caminho, Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))
        else:
            pic = s.shapes.add_picture(caminho, Inches(x), Inches(y), Inches(w), Inches(h))
            ri, rb = iw / ih, w / h
            if ri > rb:   # imagem mais larga: corta laterais
                c = (1 - rb / ri) / 2
                pic.crop_left = pic.crop_right = c
            else:         # mais alta: corta em cima/baixo (favorece o topo p/ rostos)
                c = (1 - ri / rb)
                pic.crop_top, pic.crop_bottom = c * 0.25, c * 0.75
        if borda:
            pic.line.color.rgb = _rgb(PRETO)
            pic.line.width = Pt(0.75)
        sombra = (6 if borda else 0) if sombra is None else sombra
        if sombra:
            self.sombra(pic, sombra)
        if nome:
            pic.name = nome
        return pic

    def logo(self, s, caminho, box, area=0.42, alinhar='c', escurecer_branco=False):
        """Um logo limpo (sem fundo branco, aparado) encaixado e centrado em box, com área visual normalizada."""
        from PIL import Image
        limpo = logo_limpo(caminho, escurecer_branco)
        with Image.open(limpo) as im:
            iw, ih = im.size
        x, y, w, h = box
        lw, lh = _caixa_logo(iw, ih, w, h, area, _densidade_logo(limpo))
        lx = x + {'c': (w - lw) / 2, 'l': 0, 'r': w - lw}[alinhar]
        return s.shapes.add_picture(limpo, Inches(lx), Inches(y + (h - lh) / 2), Inches(lw), Inches(lh))

    def galeria(self, s, itens, cols, box=AREA, gap=0.25, borda=True, modo='conter', leg_h=0.32, trilho=False):
        """Grade de imagens. itens: caminho ou (caminho, legenda|None). Em 'conter' a imagem inteira aparece,
        a legenda cola embaixo dela e o conjunto fica centrado na célula; em 'cobrir' a célula é preenchida.
        trilho=True: faixa preta atrás de cada fileira (padrão PF para fileiras de fotos de evento)."""
        from PIL import Image
        itens = [(it, None) if isinstance(it, str) else it for it in itens]
        celulas = grade(len(itens), cols, box, gap)
        if trilho:
            for r0 in range(0, len(celulas), cols):
                x, y, w, h = celulas[r0]
                lh = leg_h if any(l for _, l in itens[r0:r0 + cols]) else 0
                self.trilho(s, y + (h - lh) * 0.2, (h - lh) * 0.6, x + w * 0.5)
        for (img, leg), (x, y, w, h) in zip(itens, celulas):
            lh = leg_h if leg else 0
            if modo == 'conter' and img and os.path.exists(img):
                with Image.open(img) as im:
                    iw, ih = im.size
                esc = min(w / iw, (h - lh) / ih)
                fw, fh = iw * esc, ih * esc
                fx, fy = x + (w - fw) / 2, y + (h - fh - lh) / 2
                self.imagem(s, img, (fx, fy, fw, fh), borda=borda, modo='cobrir')
                ly = fy + fh + 0.06
            else:
                self.imagem(s, img, (x, y, w, h - lh), borda=borda, modo='cobrir')
                ly = y + h - lh + 0.06
            if leg:
                self.texto(s, (x, ly, w, lh - 0.06), leg, tam=12, negrito=True, cor=GRAFITE, alinhar='c', checar=False)

    def blocos(self, s, boxes, specs, tam=15, tam_titulo=17):
        """Blocos cinza lado a lado (título + bullets) com a MESMA altura, ajustada ao conteúdo e centrada
        na vertical dos boxes. specs: [(titulo, [itens])]. Retorna (y0, altura) para alinhar vizinhos."""
        def precisa(box, itens):
            iw = box[2] - 0.85
            lin = sum(max(1, -(-_largura(str(t).replace('**', ''), tam) * 1.08 // iw)) for t in itens)
            return 0.85 + lin * tam * 1.25 / 72 + (len(itens) - 1) * 6 / 72 + 0.4
        hh = min(min(b[3] for b in boxes), max(precisa(b, it) for b, (_, it) in zip(boxes, specs)) + 0.2)
        y0 = boxes[0][1] + (boxes[0][3] - hh) / 2
        for (x, _, w, _), (tit, itens) in zip(boxes, specs):
            self.bloco(s, (x, y0, w, hh))
            self.texto(s, (x + 0.3, y0 + 0.25, w - 0.6, 0.4), tit, tam=tam_titulo, negrito=True, cor=PRETO)
            self.texto(s, (x + 0.3, y0 + 0.8, w - 0.6, hh - 1.0), itens, tam=tam, bullets=True, espaco=6)
        return y0, hh

    def icone_circulo(self, s, nome, x, y, d=0.6, invertido=False):
        """Ícone branco em círculo preto (ou preto em círculo cinza-claro se invertido)."""
        self.retangulo(s, (x, y, d, d), preenchimento=FUNDO if invertido else PRETO, forma=MSO_SHAPE.OVAL)
        m = d * 0.24
        s.shapes.add_picture(icone(nome, branco=not invertido), Inches(x + m), Inches(y + m), Inches(d - 2 * m), Inches(d - 2 * m))

    def _linha_gradiente(self, s, x1, x2, y, cor='FFFFFF', espessura=1.75, lado='ambos'):
        """Linha fina com pontas esmaecidas (as linhas que ladeiam os títulos dos divisores)."""
        c = self.linha(s, x1, y, x2, y, cor=cor, espessura=espessura)
        ln = c.line._get_or_add_ln()
        for el in ln.findall(qn('a:solidFill')):
            ln.remove(el)
        grad = etree.Element(qn('a:gradFill'))
        lst = etree.SubElement(grad, qn('a:gsLst'))
        paradas = {'ambos': [(0, 0), (30, 100), (70, 100), (100, 0)],
                   'esquerda': [(0, 0), (35, 100), (100, 100)],
                   'direita': [(0, 100), (65, 100), (100, 0)]}[lado]
        for pos, alpha in paradas:
            gs = etree.SubElement(lst, qn('a:gs'))
            gs.set('pos', str(pos * 1000))
            clr = etree.SubElement(gs, qn('a:srgbClr'))
            clr.set('val', cor)
            a = etree.SubElement(clr, qn('a:alpha'))
            a.set('val', str(alpha * 1000))
        lin = etree.SubElement(grad, qn('a:lin'))
        lin.set('ang', '0')
        lin.set('scaled', '0')
        ln.insert(0, grad)
        return c

    def notas(self, s, texto):
        s.notes_slide.notes_text_frame.text = texto

    # ------------------------------------------------------------ slides-base
    def _fundo_escuro(self, fundo):
        s = self._novo(self._lay_branco)
        caminho = FUNDOS.get(fundo, fundo)
        s.shapes.add_picture(caminho, 0, 0, self.prs.slide_width, self.prs.slide_height).name = 'Fundo'
        return s

    def _titulo_com_linhas(self, s, titulo, y_linha=LINHA_DIV_Y, tam=40, sobre=None, tam_sobre=28):
        larg = _largura(titulo, tam, fonte=FONTE_DIV)
        if larg > 9.5:
            self._aviso(f"AVISO título de divisor longo demais ({larg:.1f}in): '{titulo}' — encurte")
        h = tam * 1.25 / 72
        self.texto(s, (0.8, y_linha - h / 2 - 0.05, SLIDE_W - 1.6, h), titulo, tam=tam, cor=BRANCO, alinhar='c',
                   ancora='m', fonte=FONTE_DIV, entrelinha=1.0, checar=False, nome='Título')
        if sobre:
            hs = tam_sobre * 1.25 / 72
            self.texto(s, (0.8, y_linha - h / 2 - hs - 0.02, SLIDE_W - 1.6, hs), sobre, tam=tam_sobre, cor=BRANCO,
                       alinhar='c', ancora='b', fonte=FONTE_DIV, entrelinha=1.0, checar=False, nome='Sobretítulo')
        cx = SLIDE_W / 2
        gap = 0.4
        esq_fim = cx - larg / 2 - gap
        dir_ini = cx + larg / 2 + gap
        if esq_fim - 0.8 > 0.6:
            self._linha_gradiente(s, 0.8, esq_fim, y_linha + 0.02, lado='esquerda')
            self._linha_gradiente(s, dir_ini, SLIDE_W - 0.8, y_linha + 0.02, lado='direita')

    def divisor(self, titulo, sobre=None, fundo='mercado', notas=None):
        """Divisor de seção: fundo escuro, título branco Montserrat ladeado por duas linhas.
        sobre='Poli Finance 2027.1' reproduz o formato em duas linhas do Unboarding."""
        s = self._fundo_escuro(fundo)
        self._titulo_com_linhas(s, titulo, sobre=sobre)
        if notas:
            self.notas(s, notas)
        return s

    def capa(self, titulo, sobre='Poli Finance', subtitulo=None, data=None, fundo='mercado', notas=None):
        """Capa: logo branco no topo, título com linhas, subtítulo e data/local."""
        s = self._fundo_escuro(fundo)
        lw = 2.9
        s.shapes.add_picture(LOGO_BRANCO, Inches((SLIDE_W - lw) / 2), Inches(0.95), Inches(lw), Inches(lw * LOGO_RATIO)).name = 'Logo'
        self._titulo_com_linhas(s, titulo, y_linha=3.85, tam=40, sobre=sobre)
        if subtitulo:
            self.texto(s, (1.5, 4.5, SLIDE_W - 3.0, 0.9), subtitulo, tam=18, cor=CINZA_MEDIO, alinhar='c',
                       fonte=FONTE_DIV, nome='Subtítulo')
        if data:
            self.texto(s, (1.5, 6.55, SLIDE_W - 3.0, 0.4), data, tam=12, cor=CINZA_MEDIO, alinhar='c',
                       fonte=FONTE_DIV, nome='Data')
        if notas:
            self.notas(s, notas)
        return s

    def encerramento(self, titulo=None, contatos=None, fundo='arquitetura', notas=None):
        """Encerramento: logo branco central ladeado pelas linhas; opcionalmente 'Obrigado' e contatos.
        contatos: lista de (icone, texto), ex.: [('site','polifinance.com.br'), ('instagram','@polifinance')]."""
        s = self._fundo_escuro(fundo)
        lw = 3.6
        lh = lw * LOGO_RATIO
        y_logo = 2.55 if (titulo or contatos) else LINHA_DIV_Y - lh / 2
        s.shapes.add_picture(LOGO_BRANCO, Inches((SLIDE_W - lw) / 2), Inches(y_logo), Inches(lw), Inches(lh)).name = 'Logo'
        yl = y_logo + lh / 2
        self._linha_gradiente(s, 0.8, (SLIDE_W - lw) / 2 - 0.4, yl, lado='esquerda')
        self._linha_gradiente(s, (SLIDE_W + lw) / 2 + 0.4, SLIDE_W - 0.8, yl, lado='direita')
        if titulo:
            self.texto(s, (1.5, y_logo + lh + 0.35, SLIDE_W - 3.0, 0.6), titulo, tam=28, cor=BRANCO, alinhar='c',
                       fonte=FONTE_DIV, checar=False)
        if contatos:
            n = len(contatos)
            larg = 3.2
            x0 = (SLIDE_W - n * larg) / 2
            for i, (ic, txt) in enumerate(contatos):
                cx = x0 + i * larg
                s.shapes.add_picture(icone(ic, branco=True), Inches(cx + 0.1), Inches(6.12), Inches(0.26), Inches(0.26))
                self.texto(s, (cx + 0.46, 6.08, larg - 0.5, 0.34), txt, tam=12, cor=BRANCO, ancora='m',
                           fonte=FONTE_DIV, checar=False)
        if notas:
            self.notas(s, notas)
        return s

    def slide(self, kicker, titulo, notas=None):
        """Slide de conteúdo do mestre: kicker cinza itálico (seção) + título em negrito com a barra vertical,
        logo no canto, onda à esquerda e rodapé 'Poli Finance <período> | Acadêmico | Research | Financeiro'."""
        s = self._novo(self._lay_conteudo)
        for ph in list(s.placeholders):
            idx = ph.placeholder_format.idx
            if idx == 0:
                ph.text_frame.text = kicker
            elif idx == 13:
                ph.text_frame.text = titulo
            else:
                ph._element.getparent().remove(ph._element)
        if _largura(titulo, 32, bold=True) > 9.5:
            self._aviso(f"AVISO título longo (>1 linha a 32pt): '{titulo}' — encurte")
        if notas:
            self.notas(s, notas)
        return s

    # ------------------------------------------------------------ componentes de conteúdo
    def subtitulo(self, s, texto, box=None, tam=16):
        """Linha de apoio logo abaixo do título (frase-resumo do slide)."""
        box = box or (AREA[0], AREA[1] - 0.05, AREA[2], 0.4)
        return self.texto(s, box, texto, tam=tam, cor=TEXTO, nome='Subtítulo')

    def bullets(self, s, itens, box=AREA, tam=16, cor=TEXTO):
        return self.texto(s, box, list(itens), tam=tam, cor=cor, bullets=True, espaco=8, entrelinha=1.1)

    def cards(self, s, itens, cols=None, box=AREA, gap=0.3, tam_titulo=None, tam_texto=None, altura=None, trilho=False):
        """Cards em grade (fundo cinza-claro). itens: dict(titulo, texto=None, icone=None, numero=None).
        Ícone branco em círculo preto no topo, ou um número grande se 'numero'. A altura segue o conteúdo
        (mín. 60% da área) e o bloco fica centrado verticalmente em box; altura= força um valor.
        Sem tam_titulo/tam_texto, a fonte cresce até o maior tamanho que cabe (sem quebrar palavras).
        Cards = blocos arredondados com contorno preto. trilho=True (1 fileira): faixa preta atrás dos cards."""
        n = len(itens)
        cols = cols or (n if n <= 4 else (3 if n in (5, 6, 9) else 4))
        rows = (n + cols - 1) // cols
        x, y, w, h = box
        cw = (w - gap * (cols - 1)) / cols
        pad = 0.28
        iw = cw - 2 * pad

        def linhas(txt, tam, bold=False):
            if not txt:
                return 0
            return sum(max(1, -(-_largura(par, tam, bold) * (1.0 if bold else 1.08) // iw)) for par in str(txt).split('\n'))

        def topo(it):
            return 0.85 if it.get('icone') else (0.75 if it.get('numero') else 0)

        def precisa_com(tt, tx):
            return max(pad + topo(it) + linhas(it['titulo'], tt, True) * tt * 1.2 / 72 + 0.1
                       + linhas(it.get('texto'), tx) * tx * 1.25 / 72 + pad for it in itens)

        def palavra_cabe(tt, tx):
            for it in itens:
                for t, tam, b in ((it['titulo'], tt, True), (it.get('texto') or '', tx, False)):
                    if any(_largura(p, tam, b) * 1.18 > iw for p in str(t).split()):
                        return False
            return True

        disp = (h - gap * (rows - 1)) / rows
        if tam_titulo is None or tam_texto is None:
            for tt, tx in ((24, 18), (22, 17), (20, 16), (19, 15), (18, 14), (16, 13), (15, 12)):
                if precisa_com(tt, tx) * 1.1 + 0.35 <= disp * 0.85 and palavra_cabe(tt, tx):
                    break
            tam_titulo, tam_texto = tam_titulo or tt, tam_texto or tx
        precisa = precisa_com(tam_titulo, tam_texto)
        ch = altura or min(disp, max(precisa + 0.35, disp * 0.6))
        tot = rows * ch + (rows - 1) * gap
        y0 = y + (h - tot) / 2 if altura is None else y
        if trilho:
            for r in range(rows):
                self.trilho(s, y0 + r * (ch + gap) + ch * 0.18, ch * 0.64, x + cw * 0.75)
        for i, it in enumerate(itens):
            r, c = divmod(i, cols)
            cx, cy0 = x + c * (cw + gap), y0 + r * (ch + gap)
            self.bloco(s, (cx, cy0, cw, ch))
            cy = cy0 + pad
            if it.get('icone'):
                self.icone_circulo(s, it['icone'], cx + pad, cy, 0.62)
            elif it.get('numero'):
                self.texto(s, (cx + pad, cy - 0.05, iw, 0.65), str(it['numero']), tam=36, negrito=True, cor=PRETO, checar=False)
            cy += topo(it)
            th = linhas(it['titulo'], tam_titulo, True) * tam_titulo * 1.2 / 72
            self.texto(s, (cx + pad, cy, iw, th + 0.05), it['titulo'], tam=tam_titulo, negrito=True, cor=PRETO, checar=False)
            cy += th + 0.1
            if it.get('texto'):
                self.texto(s, (cx + pad, cy, iw, cy0 + ch - cy - pad + 0.1), it['texto'], tam=tam_texto)

    def lista_icones(self, s, itens, box=AREA, tam_titulo=16, tam_texto=13, d=0.55):
        """Linhas com ícone em círculo + título + texto. itens: dict(icone, titulo, texto)."""
        x, y, w, h = box
        n = len(itens)
        rh = h / n
        for i, it in enumerate(itens):
            ry = y + i * rh
            self.icone_circulo(s, it['icone'], x, ry + 0.05, d)
            tx = x + d + 0.3
            self.texto(s, (tx, ry, w - (tx - x), 0.34), it['titulo'], tam=tam_titulo, negrito=True, cor=PRETO)
            if it.get('texto'):
                self.texto(s, (tx, ry + 0.38, w - (tx - x), rh - 0.45), it['texto'], tam=tam_texto)
            if i < n - 1:
                self.linha(s, tx, ry + rh - 0.06, x + w, ry + rh - 0.06, cor=CINZA_CLARO, espessura=0.75)

    def numeros(self, s, itens, box=None, tam=40):
        """Faixa de números-chave. itens: (numero, rotulo). Separadores verticais finos."""
        box = box or (AREA[0], AREA[1], AREA[2], 1.4)
        x, y, w, h = box
        n = len(itens)
        cw = w / n
        tam = min([tam] + [int(tam * (cw - 0.3) / max(_largura(str(nm), tam, True), 0.01)) for nm, _ in itens])
        for i, (num, rot) in enumerate(itens):
            cx = x + i * cw
            self.texto(s, (cx + 0.15, y, cw - 0.3, tam * 1.25 / 72), str(num), tam=tam, negrito=True, cor=PRETO,
                       alinhar='c', checar=False)
            self.texto(s, (cx + 0.15, y + tam * 1.25 / 72 + 0.05, cw - 0.3, h - tam * 1.25 / 72 - 0.05), rot, tam=13,
                       cor=TEXTO, alinhar='c')
            if i:
                self.linha(s, cx, y + 0.1, cx, y + h - 0.1, cor=CINZA_CLARO, espessura=1)

    def linha_tempo(self, s, marcos, box=None, tam_texto=13):
        """Linha do tempo horizontal. marcos: dict(data, titulo, texto=None)."""
        box = box or (AREA[0], AREA[1] + 0.6, AREA[2], 3.9)
        x, y, w, h = box
        n = len(marcos)
        if tam_texto == 13 and n <= 4:
            tam_texto = 16
        ly = y + 0.95
        self.linha(s, x, ly, x + w, ly, cor=PRETO, espessura=1.5)
        cw = w / n
        for i, m in enumerate(marcos):
            cx = x + i * cw + cw / 2
            d = 0.3
            self.retangulo(s, (cx - d / 2, ly - d / 2, d, d), preenchimento=PRETO, forma=MSO_SHAPE.OVAL)
            self.texto(s, (cx - cw / 2 + 0.1, y, cw - 0.2, 0.6), m['data'], tam=24, negrito=True, cor=PRETO,
                       alinhar='c', ancora='b')
            self.texto(s, (cx - cw / 2 + 0.1, ly + 0.35, cw - 0.2, 0.5), m['titulo'], tam=18, negrito=True,
                       cor=PRETO, alinhar='c')
            if m.get('texto'):
                tw = cw - 0.5
                nl = sum(max(1, -(-_largura(p.replace('**', ''), tam_texto) * 1.08 // (tw - 0.3)))
                         for p in str(m['texto']).split('\n'))
                bh = min(y + h - ly - 0.95, nl * tam_texto * 1.25 / 72 + 0.35)
                self.bloco(s, (cx - tw / 2, ly + 0.95, tw, bh))
                self.texto(s, (cx - tw / 2 + 0.15, ly + 0.95, tw - 0.3, bh), m['texto'],
                           tam=tam_texto, alinhar='c', ancora='m')

    def processo(self, s, etapas, box=None):
        """Fluxo em etapas (chevrons pretos/cinza). etapas: dict(titulo, texto=None)."""
        x, y, w, h = box or AREA
        n = len(etapas)
        cw = w / n
        ch = 1.25 if h >= 2.5 else min(0.9, h)
        entalhe = ch * 0.5                       # recorte do chevron (fundo branco): texto branco não pode entrar nele

        def faixa(i):                            # área útil do texto dentro da etapa i
            x0 = x + i * cw + (entalhe + 0.05 if i else 0.2)
            return x0, x + (i + 1) * cw + 0.12 - entalhe * 0.55 - x0

        tt = 18 if n <= 3 else (16 if n == 4 else 15)
        while tt > 11 and any(_largura(p, tt, True) * 1.2 > faixa(i)[1] for i, e in enumerate(etapas) for p in e['titulo'].split()):
            tt -= 1
        tx = 17 if n <= 4 else 15
        com_texto = any(e.get('texto') for e in etapas)
        th = 0
        if com_texto:
            th = max(sum(max(1, -(-_largura(p.replace('**', ''), tx) * 1.08 // (cw - 0.5))) for p in str(e.get('texto') or '').split('\n'))
                     for e in etapas) * tx * 1.3 / 72 + 0.1
        bloco = ch + (0.35 + th if com_texto else 0)
        y0 = y + max(0, (h - bloco) / 2) if box is None or h > bloco + 0.2 else y
        for i, e in enumerate(etapas):    # formas primeiro: o bico de uma não cobre o texto da seguinte
            forma = MSO_SHAPE.PENTAGON if i == 0 else MSO_SHAPE.CHEVRON
            cor = PRETO if i % 2 == 0 else GRAFITE
            self.retangulo(s, (x + i * cw, y0, cw + 0.12, ch), preenchimento=cor, forma=forma)
        for i, e in enumerate(etapas):
            fx, fw = faixa(i)
            self.texto(s, (fx, y0, fw, ch), e['titulo'], tam=tt, negrito=True, cor=BRANCO,
                       alinhar='c', ancora='m', checar=False)
            if e.get('texto'):
                self.bloco(s, (x + i * cw + 0.15, y0 + ch + 0.3, cw - 0.3, th + 0.15), contorno=False)
                self.texto(s, (x + i * cw + 0.25, y0 + ch + 0.3, cw - 0.5, th + 0.15), e['texto'], tam=tx,
                           alinhar='c', ancora='m')

    def equipe(self, s, pessoas, cols=None, box=AREA, foto_h=None, tam_nome=12):
        """Grade de fotos 3:4 com contorno preto (padrão Board/Senior do mestre).
        pessoas: dict(foto, nome, cargo=None, itens=None). Fotos o MAIOR possível na área.
        Sem 'itens': nome em negrito e cargo itálico cinza abaixo da foto.
        Com 'itens' (atribuições, ex.: Board): nome acima da foto, cargo em negrito abaixo e bullets curtos
        — junta "quem é" e "o que faz" num slide só."""
        n = len(pessoas)
        cols = cols or min(n, 5)
        rows = (n + cols - 1) // cols
        x, y, w, h = box
        com_itens = any(p.get('itens') for p in pessoas)
        topo = 0.3 if com_itens else 0
        if com_itens:
            ni = max(len(p.get('itens') or []) for p in pessoas)
            legenda = 0.4 + ni * 0.27 + 0.05
        else:
            legenda = 0.55 if any(p.get('cargo') for p in pessoas) else 0.32
        fh_max = (h - (rows - 1) * 0.25) / rows - legenda - topo
        fw_max = (w - (cols - 1) * 0.3) / cols
        fh = foto_h or min(fh_max, fw_max / 0.75, 3.0)
        fw = fh * 0.75
        col_w = max(fw, min(fw + 0.5, (w - (cols - 1) * 0.2) / cols)) if com_itens else fw
        gap_x = min(0.45 if not com_itens else 0.3, (w - cols * col_w) / max(cols - 1, 1)) if cols > 1 else 0
        total_w = cols * col_w + (cols - 1) * gap_x
        bloco_h = rows * (topo + fh + legenda) + (rows - 1) * 0.25
        x0, y0 = x + (w - total_w) / 2, y + max(0, (h - bloco_h) / 2)
        for i, p in enumerate(pessoas):
            r, c = divmod(i, cols)
            na_linha = min(cols, n - r * cols)
            off = (cols - na_linha) * (col_w + gap_x) / 2
            cx = x0 + off + c * (col_w + gap_x)
            px = cx + (col_w - fw) / 2
            py = y0 + r * (topo + fh + legenda + 0.25) + topo
            self.imagem(s, p.get('foto'), (px, py, fw, fh), borda=True, sombra=0)
            if com_itens:
                self.texto(s, (cx - 0.1, py - topo, col_w + 0.2, topo - 0.03), p['nome'], tam=tam_nome, negrito=True,
                           cor=PRETO, alinhar='c', ancora='b', checar=False)
                self.texto(s, (cx - 0.1, py + fh + 0.06, col_w + 0.2, 0.32), p.get('cargo') or '', tam=tam_nome + 2,
                           negrito=True, cor=PRETO, alinhar='c', checar=False)
                if p.get('itens'):
                    self.texto(s, (cx, py + fh + 0.42, col_w, legenda - 0.42), p['itens'], tam=tam_nome - 1,
                               bullets=True, espaco=2)
                continue
            self.texto(s, (px - 0.15, py + fh + 0.06, fw + 0.3, 0.25), p['nome'], tam=tam_nome, negrito=True,
                       cor=PRETO, alinhar='c', checar=False)
            if p.get('cargo'):
                self.texto(s, (px - 0.15, py + fh + 0.3, fw + 0.3, 0.25), p['cargo'], tam=tam_nome - 1, cor=CINZA,
                           alinhar='c', italico=True, checar=False)

    def logos(self, s, imagens, cols=5, box=AREA, gap=0.25, moldura=False, area=0.42, fundo=None):
        """Parede de logos (parceiros, empresas). imagens: caminhos; ou (caminho, nome) — sem arquivo vira texto.
        Cada logo passa por logo_limpo (sem fundo branco, aparado) e recebe peso visual parecido.
        Padrão sem moldura (parede limpa); moldura=True desenha células com contorno cinza-claro;
        moldura='cartao': cada logo num cartão arredondado com contorno e sombra de 3pt (poucos logos de
        destaque, ex.: empresas do Case de Férias); fundo=FUNDO põe um painel arredondado atrás do grupo."""
        if fundo:
            self.bloco(s, box, preenchimento=fundo)
            box = (box[0] + 0.15, box[1] + 0.15, box[2] - 0.3, box[3] - 0.3)
        for item, (x, y, w, h) in zip(imagens, grade(len(imagens), cols, box, gap)):
            caminho, nome = (item if isinstance(item, (tuple, list)) else (item, None))
            if moldura == 'cartao':
                self.bloco(s, (x, y, w, h), sombra=3, raio=0.12)
            elif moldura:
                self.retangulo(s, (x, y, w, h), preenchimento=BRANCO, borda=CINZA_CLARO, espessura=0.75)
            if caminho and os.path.exists(caminho):
                self.logo(s, caminho, (x + 0.1 * w, y + 0.15 * h, 0.8 * w, 0.7 * h), area=area)
            else:
                self.texto(s, (x + 0.1, y, w - 0.2, h), nome or os.path.basename(str(caminho)), tam=14, negrito=True,
                           cor=GRAFITE, alinhar='c', ancora='m', checar=False)

    def resultados(self, s, competicao, resultados, box, logo=None, destaque=None, d=0.42):
        """'Medalhas' de uma competição. resultados: lista de (ano, [posições]),
        ex.: [(2018, ['1º']), (2019, ['1º', '3º'])]. 1º = círculo preto; 2º/3º = cinza; demais = contorno.
        box largo (>= 6in) → faixa horizontal: nome/logo à esquerda, medalhas à direita (ideal: 1 competição
        por linha, até 5 por slide). box estreito → bloco com nome em cima e medalhas quebrando por ano."""
        x, y, w, h = box
        if w >= 6:
            self.retangulo(s, box, preenchimento=FUNDO)
        else:
            self.bloco(s, box)
        pad = 0.25
        if w >= 6:
            nw = min(3.3, w * 0.3)
            if logo:
                self.logo(s, logo, (x + pad, y + 0.12, nw - pad, h * 0.5), area=0.5, alinhar='l')
                self.texto(s, (x + pad, y + h * 0.58, nw - pad, h * 0.4), competicao, tam=13, negrito=True, cor=PRETO, checar=False)
            else:
                self.texto(s, (x + pad, y, nw - pad, h), competicao, tam=16, negrito=True, cor=PRETO, ancora='m')
            area = (x + nw + 0.2, y, w - nw - 0.2 - pad, h)
            if destaque:
                self.texto(s, (x + w - 2.6 - pad, y, 2.6, h), destaque, tam=12, ancora='m', alinhar='r')
                area = (area[0], y, area[2] - 2.8, h)
        else:
            th = 0.3 * max(1, int(-(-_largura(competicao, 15, True) // (w - 2 * pad))))
            self.texto(s, (x + pad, y + 0.18, w - 2 * pad, th), competicao, tam=15, negrito=True, cor=PRETO, checar=False)
            cy = y + 0.18 + th + 0.1
            if logo:
                self.logo(s, logo, (x + pad, cy, w - 2 * pad, 0.85), area=0.55)
                cy += 0.95
            area = (x + pad, cy, w - 2 * pad, y + h - cy - (0.6 if destaque else 0.1))
            if destaque:
                self.texto(s, (x + pad, y + h - 0.6, w - 2 * pad, 0.5), destaque, tam=11, alinhar='c', checar=False)
        ax, ay, aw, ah = area
        passo, gap_ano, lh = d + 0.07, 0.22, d + 0.36
        # quebra em linhas sem separar um ano
        linhas_, atual, larg = [], [], 0
        for ano, poss in resultados:
            gw = len(poss) * passo - 0.07
            extra = gw + (gap_ano if atual else 0)
            if atual and larg + extra > aw:
                linhas_.append((atual, larg)); atual, larg = [], 0; extra = gw
            atual.append((ano, poss)); larg += extra
        if atual:
            linhas_.append((atual, larg))
        if len(linhas_) * lh > ah + 0.05:
            self._aviso(f"AVISO medalhas de '{competicao}' não cabem — aumente o box ou use faixa larga")
        cy = ay + (ah - len(linhas_) * lh) / 2 + 0.02
        for grupo, larg in linhas_:
            px = ax + (aw - larg) / 2 if w < 6 else ax
            for ano, poss in grupo:
                ini = px
                for pos in poss:
                    ouro = str(pos).startswith('1')
                    prata = str(pos)[:1] in ('2', '3')
                    self.retangulo(s, (px, cy, d, d), preenchimento=PRETO if ouro else (CINZA if prata else BRANCO),
                                   borda=None if (ouro or prata) else CINZA, forma=MSO_SHAPE.OVAL)
                    self.texto(s, (px - 0.05, cy, d + 0.1, d), str(pos), tam=11, negrito=True,
                               cor=BRANCO if (ouro or prata) else GRAFITE, alinhar='c', ancora='m', checar=False)
                    px += passo
                fim = px - 0.07
                self.texto(s, ((ini + fim) / 2 - 0.4, cy + d + 0.04, 0.8, 0.24), str(ano), tam=11, negrito=True,
                           cor=GRAFITE, alinhar='c', checar=False)
                px = fim + gap_ano
            cy += lh

    def tabela(self, s, cabecalho, linhas, box=AREA, larguras=None, tam=13, alinhar=None):
        """Tabela nativa: cabeçalho preto/branco, linhas zebradas, sem grade vertical."""
        x, y, w, h = box
        nr, nc = len(linhas) + 1, len(cabecalho)
        rh = min(0.6, h / nr)
        gt = s.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(rh * nr))
        tbl = gt.table
        tblPr = tbl._tbl.tblPr
        for k in ('firstRow', 'bandRow'):
            tblPr.set(k, '0')
        sty = tblPr.find(qn('a:tableStyleId'))
        if sty is not None:
            sty.text = '{5940675A-B579-460E-94D1-54222C63F5DA}'  # No Style, Table Grid → zeramos as bordas abaixo
        pesos = larguras or [1] * nc
        for j, p in enumerate(pesos):
            tbl.columns[j].width = Inches(w * p / sum(pesos))
        alinhar = alinhar or (['l'] + ['c'] * (nc - 1))
        for i in range(nr):
            tbl.rows[i].height = Inches(rh)
            for j in range(nc):
                cel = tbl.cell(i, j)
                val = cabecalho[j] if i == 0 else linhas[i - 1][j]
                cel.fill.solid()
                cel.fill.fore_color.rgb = _rgb(PRETO if i == 0 else (FUNDO if i % 2 == 0 else BRANCO))
                cel.margin_left = cel.margin_right = Inches(0.1)
                cel.margin_top = cel.margin_bottom = Inches(0.03)
                cel.vertical_anchor = MSO_ANCHOR.MIDDLE
                tf = cel.text_frame
                tf.text = ''
                p = tf.paragraphs[0]
                p.alignment = {'l': PP_ALIGN.LEFT, 'c': PP_ALIGN.CENTER, 'r': PP_ALIGN.RIGHT}[alinhar[j]]
                r = p.add_run()
                r.text = str(val)
                r.font.size = Pt(tam)
                r.font.name = FONTE
                r.font.bold = (i == 0) or (j == 0)
                r.font.color.rgb = _rgb(BRANCO if i == 0 else (PRETO if j == 0 else TEXTO))
                tcPr = cel._tc.get_or_add_tcPr()
                for lado in ('a:lnL', 'a:lnR', 'a:lnT', 'a:lnB'):
                    ln = etree.SubElement(tcPr, qn(lado))
                    if lado == 'a:lnB' and i == nr - 1:
                        ln.set('w', str(int(Pt(1.0))))
                        sf = etree.SubElement(ln, qn('a:solidFill'))
                        etree.SubElement(sf, qn('a:srgbClr')).set('val', PRETO)
                    else:
                        ln.set('w', '0')
                        etree.SubElement(ln, qn('a:noFill'))
                # a ordem do schema exige ln* antes do fill: move o solidFill para o fim
                for f in tcPr.findall(qn('a:solidFill')):
                    tcPr.remove(f)
                    tcPr.append(f)
        return gt

    def organograma(self, s, niveis, box=AREA, tam=13):
        """Organograma por níveis. niveis: lista de listas de rótulos, do topo para a base.
        Nível 0 = caixa preta; demais = contorno preto. Conectores em 'barramento'."""
        x, y, w, h = box
        nl = len(niveis)
        bh = 0.62
        vgap = (h - nl * bh) / max(nl - 1, 1)
        vgap = min(vgap, 0.9)
        tot_h = nl * bh + (nl - 1) * vgap
        y0 = y + (h - tot_h) / 2
        centros_prev = None
        for li, nivel in enumerate(niveis):
            n = len(nivel)
            bw = min(2.6, (w - (n - 1) * 0.3) / n)
            gx = 0.3 if n > 1 else 0
            tw = n * bw + (n - 1) * gx
            x0 = x + (w - tw) / 2
            by = y0 + li * (bh + vgap)
            centros = []
            for i, rot in enumerate(nivel):
                bx = x0 + i * (bw + gx)
                self.retangulo(s, (bx, by, bw, bh), preenchimento=PRETO if li == 0 else BRANCO,
                               borda=None if li == 0 else PRETO, espessura=1)
                self.texto(s, (bx + 0.08, by, bw - 0.16, bh), rot, tam=tam, negrito=True,
                           cor=BRANCO if li == 0 else PRETO, alinhar='c', ancora='m')
                centros.append(bx + bw / 2)
            if centros_prev:
                bus_y = by - vgap / 2
                topo = by - vgap
                xm = sum(centros_prev) / len(centros_prev)
                for cxp in centros_prev:
                    self.linha(s, cxp, topo, cxp, bus_y, espessura=1)
                xs = centros + centros_prev
                self.linha(s, min(xs), bus_y, max(xs), bus_y, espessura=1)
                for c in centros:
                    self.linha(s, c, bus_y, c, by, espessura=1)
            centros_prev = centros

    def estrutura(self, s, linhas, grupos=(), box=AREA, tam=18, gap=0.28):
        """Estrutura em faixas de blocos (sem conectores), com grupos tracejados e etiqueta — ex.: Board
        envolvendo Presidência/VP e Células. linhas: lista de faixas, do topo para a base; faixa = lista de
        itens ou dict(itens=[...], largura=1.0, estilo='cinza'). item = 'Rótulo' | ('Rótulo', peso) |
        dict(rotulo, peso=1, estilo). estilos: 'preto' (preenchido, texto branco), 'grafite' (cinza escuro,
        texto branco), 'medio' (cinza 7F7F7F, texto branco), 'cinza' (F2F2F2, texto preto), 'contorno' (branco com borda preta).
        grupos: [(rotulo, primeira_faixa, ultima_faixa)] — moldura tracejada com etiqueta preta."""
        cores = {'preto': (PRETO, BRANCO, None), 'grafite': (GRAFITE, BRANCO, None), 'medio': (CINZA, BRANCO, None),
                 'cinza': (FUNDO, PRETO, None), 'contorno': (BRANCO, PRETO, PRETO)}
        x, y, w, h = box
        linhas = [l if isinstance(l, dict) else dict(itens=l) for l in linhas]
        n = len(linhas)
        ini = {g[1]: g for g in grupos}
        fim = {g[2]: g for g in grupos}
        dentro = lambda i: any(g[1] <= i <= g[2] for g in grupos)
        topo_g, base_g, pad = 0.45, 0.25, 0.3
        extra = len(grupos) * (topo_g + base_g)
        bh = min(1.0, (h - extra - (n - 1) * gap) / n)
        tot = n * bh + (n - 1) * gap + extra
        cy = y + (h - tot) / 2
        ys, gy = [], {}
        for i in range(n):
            if i in ini:
                gy[ini[i][0]] = cy
                cy += topo_g
            ys.append(cy)
            cy += bh
            if i in fim:
                cy += base_g
                gy[fim[i][0]] = (gy[fim[i][0]], cy)
            cy += gap
        for rot, a, b in grupos:
            g0, g1 = gy[rot]
            r = self.retangulo(s, (x, g0, w, g1 - g0), preenchimento=None, borda=CINZA, espessura=1)
            r.line.dash_style = 4
            tw = _largura(rot, tam - 2, True) + 0.5
            th = 0.42
            self.retangulo(s, (x + 0.35, g0 - th / 2, tw, th), preenchimento=PRETO)
            self.texto(s, (x + 0.35, g0 - th / 2, tw, th), rot, tam=tam - 2, negrito=True, cor=BRANCO,
                       alinhar='c', ancora='m')
        for i, lin in enumerate(linhas):
            lx, lw = (x + pad, w - 2 * pad) if dentro(i) else (x, w)
            lw2 = lw * lin.get('largura', 1.0)
            lx += (lw - lw2) / 2
            itens = [dict(rotulo=it) if isinstance(it, str) else
                     (dict(rotulo=it[0], peso=it[1]) if isinstance(it, (tuple, list)) else it)
                     for it in lin['itens']]
            pesos = [it.get('peso', 1) for it in itens]
            unid = (lw2 - (len(itens) - 1) * gap) / sum(pesos)
            cx = lx
            for it, pw in zip(itens, pesos):
                bw = unid * pw
                fill, cor, borda = cores[it.get('estilo', lin.get('estilo', 'cinza'))]
                self.retangulo(s, (cx, ys[i], bw, bh), preenchimento=fill, borda=borda, espessura=1)
                t = tam
                while t > 12 and max(_largura(p, t, True) for p in it['rotulo'].split('\n')) > bw - 0.3 \
                        and len(it['rotulo'].split()) == 1:
                    t -= 1
                self.texto(s, (cx + 0.1, ys[i], bw - 0.2, bh), it['rotulo'], tam=t, negrito=True, cor=cor,
                           alinhar='c', ancora='m')
                cx += bw + gap

    def destaque(self, s, texto, box, tam=20, autor=None, numero=None):
        """Caixa preta arredondada com frase em branco itálico (mensagem-chave, prazo, chamada à ação).
        numero=1,2… põe um selo numerado logo acima (tarefas que o leitor precisa cumprir, em ordem)."""
        x, y, w, h = box
        self.bloco(s, box, preenchimento=PRETO, contorno=False)
        if numero is not None:
            self.selo(s, numero, x + w / 2, y - 0.4)
        th = h - (0.5 if autor else 0) - 0.5
        self.texto(s, (x + 0.4, y + 0.25, w - 0.8, th), texto, tam=tam, cor=BRANCO, italico=True, ancora='m')
        if autor:
            self.texto(s, (x + 0.4, y + h - 0.6, w - 0.8, 0.35), autor, tam=12, cor=CINZA_MEDIO, alinhar='r', checar=False)

    def foto_legenda(self, s, caminho, box, legenda=None):
        """Foto com contorno preto e legenda cinza itálica abaixo."""
        x, y, w, h = box
        fh = h - (0.35 if legenda else 0)
        self.imagem(s, caminho, (x, y, w, fh), borda=True)
        if legenda:
            self.texto(s, (x, y + fh + 0.06, w, 0.28), legenda, tam=11, cor=CINZA, italico=True, alinhar='c', checar=False)

    def barras(self, s, categorias, series, box, destaque=None, formato='0', titulo=None, horizontal=False):
        """Gráfico de barras nativo e editável em preto/cinza. series: {nome: [valores]}.
        destaque: índice da categoria pintada de preto (as demais em cinza) quando há 1 série."""
        x, y, w, h = box
        cd = CategoryChartData()
        cd.categories = categorias
        for nome, vals in series.items():
            cd.add_series(nome, vals)
        tipo = XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED
        gf = s.shapes.add_chart(tipo, Inches(x), Inches(y), Inches(w), Inches(h), cd)
        ch = gf.chart
        ch.has_legend = len(series) > 1
        ch.font.name = FONTE
        ch.font.size = Pt(11)
        ch.font.color.rgb = _rgb(TEXTO)
        if titulo:
            ch.has_title = True
            ch.chart_title.text_frame.text = titulo
            ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(13)
            ch.chart_title.text_frame.paragraphs[0].runs[0].font.bold = True
        else:
            ch.has_title = False
        va = ch.value_axis
        va.visible = False
        va.has_major_gridlines = False
        ca = ch.category_axis
        ca.format.line.color.rgb = _rgb(CINZA_MEDIO)
        ca.tick_labels.font.size = Pt(11)
        paleta = [PRETO, CINZA, CINZA_MEDIO, CINZA_CLARO]
        plot = ch.plots[0]
        plot.gap_width = 60
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.number_format = formato
        dl.number_format_is_linked = False
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        dl.font.size = Pt(11)
        dl.font.bold = True
        for i, ser in enumerate(plot.series):
            ser.format.fill.solid()
            ser.format.fill.fore_color.rgb = _rgb(paleta[i % 4] if len(series) > 1 or destaque is None else CINZA_MEDIO)
            if len(series) == 1 and destaque is not None:
                pt_ = ser.points[destaque]
                pt_.format.fill.solid()
                pt_.format.fill.fore_color.rgb = _rgb(PRETO)
        return gf

    def fonte(self, s, texto):
        """Nota de fonte acima do rodapé."""
        self.texto(s, (AREA[0], 6.72, AREA[2], 0.22), texto, tam=9, cor=CINZA, italico=True, checar=False)

    # ------------------------------------------------------------ salvar
    def save(self, caminho, after=None):
        """Salva. Com base= e after=N, os slides novos entram logo após o slide N do deck original."""
        if any(a is not None for _, a in self._novos):
            lst = self.prs.slides._sldIdLst
            orig = list(lst)[:self._n_inicial]
            ordem = [el for el, a in self._novos if a == 0]
            for k, el in enumerate(orig, 1):
                ordem.append(el)
                ordem += [e for e, a in self._novos if a == k]
            ordem += [e for e, a in self._novos if a is None or a > len(orig)]
            for el in list(lst):
                lst.remove(el)
            for el in ordem:
                lst.append(el)
        elif after is not None:
            lst = self.prs.slides._sldIdLst
            ids = list(lst)
            novos = ids[self._n_inicial:]
            for el in novos:
                lst.remove(el)
            for k, el in enumerate(novos):
                lst.insert(after + k, el)
        self.prs.save(caminho)
        n = len(self.prs.slides) - self._n_inicial
        print(f"salvo: {caminho} ({n} slides novos, {len(self.prs.slides)} no total)")
        for a in self.avisos:
            print(a)
        return caminho
