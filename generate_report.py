r"""
Generate Wine Quality Report v3
- Real Word TOC field with hyperlinks (\h flag, auto-updates on open)
- Full OMML equations: fractions, superscripts, subscripts, radicals, n-ary sums
- PDF-stable formatting (no blank-paragraph spacers, keep-with-next, inline images)
"""

import os
from lxml import etree
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT  = os.path.join(BASE_DIR, 'Raport_Kapturkiewicz_Cecugiewicz.docx')
IMGS = os.path.join(BASE_DIR, 'notebook_outputs')

# ══════════════════════════════════════════════════════════════════════════════
# OMML (Office Math Markup Language) helpers
# ══════════════════════════════════════════════════════════════════════════════
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'

def _e(tag):
    return etree.Element(f'{M}{tag}')

def _app(parent, items):
    if not isinstance(items, (list, tuple)):
        items = [items]
    for x in items:
        parent.append(x)

def mr(text):
    """Plain math text run"""
    r = _e('r')
    t = _e('t'); t.text = text; r.append(t)
    return r

def mi(text):
    """Italic math run (variable)"""
    r = _e('r')
    rPr = _e('rPr')
    sty = _e('sty'); sty.set(f'{M}val', 'i'); rPr.append(sty)
    r.append(rPr)
    t = _e('t'); t.text = text; r.append(t)
    return r

def mf(num, den):
    """Fraction with horizontal bar"""
    f = _e('f')
    n = _e('num'); _app(n, num); f.append(n)
    d = _e('den'); _app(d, den); f.append(d)
    return f

def msup(base, sup):
    """Superscript"""
    s = _e('sSup')
    e = _e('e'); _app(e, base); s.append(e)
    p = _e('sup'); _app(p, sup); s.append(p)
    return s

def msub(base, sub):
    """Subscript"""
    s = _e('sSub')
    e = _e('e'); _app(e, base); s.append(e)
    b = _e('sub'); _app(b, sub); s.append(b)
    return s

def msubsup(base, sub_e, sup_e):
    """Subscript + superscript"""
    s = _e('sSubSup')
    e = _e('e'); e.append(base if not isinstance(base, list) else base[0]); s.append(e)
    sb = _e('sub'); _app(sb, sub_e); s.append(sb)
    sp = _e('sup'); _app(sp, sup_e); s.append(sp)
    return s

def mrad(content):
    """Square root"""
    r = _e('rad')
    pr = _e('radPr')
    dh = _e('degHide'); dh.set(f'{M}val', '1'); pr.append(dh)
    r.append(pr)
    r.append(_e('deg'))
    e = _e('e'); _app(e, content); r.append(e)
    return r

def mnary(chr_val, sub_e=None, sup_e=None, body=None):
    """N-ary: Σ, ∏, ∫"""
    n = _e('nary')
    pr = _e('naryPr')
    ch = _e('chr'); ch.set(f'{M}val', chr_val); pr.append(ch)
    lim = _e('limLoc'); lim.set(f'{M}val', 'undOvr'); pr.append(lim)
    n.append(pr)
    sb = _e('sub')
    if sub_e is not None: _app(sb, sub_e)
    n.append(sb)
    sp = _e('sup')
    if sup_e is not None: _app(sp, sup_e)
    n.append(sp)
    e = _e('e')
    if body is not None: _app(e, body)
    n.append(e)
    return n

def mgroup(*elems):
    """Wrap elements in oMath group (for equation building)"""
    return list(elems)

def add_eq(doc, *elems, num=None):
    """
    Add a centered display equation.
    elems: list of OMML elements to put inside <m:oMath>
    num:   equation number string, e.g. '1.1'
    """
    p = doc.add_paragraph()
    p.paragraph_format.alignment     = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before  = Pt(8)
    p.paragraph_format.space_after   = Pt(8)
    p.paragraph_format.line_spacing  = Pt(26)

    oMath = _e('oMath')
    for el in elems:
        if isinstance(el, list):
            for x in el: oMath.append(x)
        else:
            oMath.append(el)
    p._p.append(oMath)

    if num:
        run = p.add_run(f'  ({num})')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
    return p

# ══════════════════════════════════════════════════════════════════════════════
# Document & style setup
# ══════════════════════════════════════════════════════════════════════════════

def create_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.left_margin   = Cm(3.5)
    sec.right_margin  = Cm(2.5)
    sec.top_margin    = Cm(2.5)
    sec.bottom_margin = Cm(2.5)

    # Normal
    ns = doc.styles['Normal']
    ns.font.name = 'Times New Roman'
    ns.font.size = Pt(12)
    ns.paragraph_format.widow_control = True

    # Heading 1 — 14 pt bold, left, no auto page-break
    h1 = doc.styles['Heading 1']
    h1.font.name  = 'Times New Roman'
    h1.font.size  = Pt(14)
    h1.font.bold  = True
    h1.font.color.rgb = RGBColor(0, 0, 0)
    h1.paragraph_format.alignment       = WD_ALIGN_PARAGRAPH.LEFT
    h1.paragraph_format.space_before    = Pt(18)
    h1.paragraph_format.space_after     = Pt(8)
    h1.paragraph_format.line_spacing    = Pt(18)
    h1.paragraph_format.keep_with_next  = True
    h1.paragraph_format.page_break_before = False

    # Heading 2 — 12 pt bold, left
    h2 = doc.styles['Heading 2']
    h2.font.name  = 'Times New Roman'
    h2.font.size  = Pt(12)
    h2.font.bold  = True
    h2.font.color.rgb = RGBColor(0, 0, 0)
    h2.paragraph_format.alignment       = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.space_before    = Pt(12)
    h2.paragraph_format.space_after     = Pt(4)
    h2.paragraph_format.line_spacing    = Pt(18)
    h2.paragraph_format.keep_with_next  = True
    h2.paragraph_format.page_break_before = False

    return doc

# ── Paragraph helpers ─────────────────────────────────────────────────────────

def fix_run(run, size=12, bold=False, italic=False, color=None):
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if color: run.font.color.rgb = color

def H1(doc, text):
    p = doc.add_heading(text, level=1)
    for r in p.runs: fix_run(r, 14, True)
    return p

def H2(doc, text):
    p = doc.add_heading(text, level=2)
    for r in p.runs: fix_run(r, 12, True)
    return p

def B(doc, text, sa=6):
    """Body paragraph — justified, first-line indent, 1.5 LS"""
    p = doc.add_paragraph(style='Normal')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before        = Pt(0)
    p.paragraph_format.space_after         = Pt(sa)
    p.paragraph_format.line_spacing        = Pt(18)
    p.paragraph_format.first_line_indent   = Cm(1.25)
    p.paragraph_format.widow_control       = True
    r = p.add_run(text); fix_run(r)
    return p

def cap(doc, num, text):
    """Figure caption — centered, italic 11pt"""
    p = doc.add_paragraph(style='Normal')
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after  = Pt(14)
    p.paragraph_format.line_spacing = Pt(18)
    r = p.add_run(f'Rysunek {num}. {text}')
    fix_run(r, 11, italic=True)
    return p

def ins_img(doc, path, w=14, cnum=None, ctxt=None):
    """Inline image + caption"""
    p_img = None
    if path and os.path.exists(path):
        try:
            doc.add_picture(path, width=Cm(w))
            p_img = doc.paragraphs[-1]
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(6)
            p_img.paragraph_format.space_after  = Pt(2)
        except Exception as ex:
            B(doc, f'[Wykres niedostępny: {ex}]')
    else:
        B(doc, f'[Wykres niedostępny – plik: {path}]')
    if cnum is not None:
        cap(doc, cnum, ctxt or '')

def toc_field(doc):
    r"""
    Insert a Word TOC field that auto-updates on open.
    \o "1-2"  → heading levels 1–2
    \h        → hyperlinks
    \z        → hide page numbers in web view
    \u        → use applied outline level
    """
    ph = doc.add_paragraph(style='Normal')
    ph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ph.paragraph_format.space_after = Pt(8)
    r = ph.add_run('[ Po otwarciu w Word kliknij prawym → Aktualizuj pole, '
                   'aby wygenerować spis z aktywnymi hiperłączami ]')
    r.font.name  = 'Times New Roman'
    r.font.size  = Pt(10)
    r.font.italic = True
    r.font.color.rgb = RGBColor(120, 120, 120)

    p = doc.add_paragraph(style='Normal')
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(0)
    run = p.add_run()

    fc_begin = OxmlElement('w:fldChar')
    fc_begin.set(qn('w:fldCharType'), 'begin')
    fc_begin.set(qn('w:dirty'), 'true')   # auto-update on open
    run._r.append(fc_begin)

    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = r' TOC \o "1-2" \h \z \u '
    run._r.append(instr)

    fc_sep = OxmlElement('w:fldChar')
    fc_sep.set(qn('w:fldCharType'), 'separate')
    run._r.append(fc_sep)

    fc_end = OxmlElement('w:fldChar')
    fc_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fc_end)

# ══════════════════════════════════════════════════════════════════════════════
# BUILD DOCUMENT
# ══════════════════════════════════════════════════════════════════════════════

doc = create_doc()

# ── Title page ────────────────────────────────────────────────────────────────
def tp(text, bold=False, sz=12, align=WD_ALIGN_PARAGRAPH.CENTER, sb=0, sa=0):
    p = doc.add_paragraph(style='Normal')
    p.alignment = align
    p.paragraph_format.space_before = Pt(sb)
    p.paragraph_format.space_after  = Pt(sa)
    p.paragraph_format.line_spacing = Pt(18)
    r = p.add_run(text); fix_run(r, sz, bold)
    return p

tp('POLITECHNIKA KRAKOWSKA', bold=True, sz=14, sb=6)
tp('im. T. Kościuszki')
tp('Wydział Inżynierii Elektrycznej i Komputerowej')
tp('Informatyka w Inżynierii Komputerowej', sa=4)

# horizontal rule
p_hr = doc.add_paragraph(style='Normal')
p_hr.paragraph_format.space_before = Pt(6)
p_hr.paragraph_format.space_after  = Pt(6)
pPr = p_hr._p.get_or_add_pPr()
pBdr = OxmlElement('w:pBdr')
bot = OxmlElement('w:bottom')
bot.set(qn('w:val'), 'single'); bot.set(qn('w:sz'), '6')
bot.set(qn('w:space'), '1');    bot.set(qn('w:color'), '000000')
pBdr.append(bot); pPr.append(pBdr)

tp('Przedmiot:', sb=120)
tp('Sztuczna Inteligencja', bold=True, sz=14, sa=8)
tp('Temat pracy:', sb=12)
tp('Zastosowanie sieci feedforward w wybranym problemie klasyfikacyjnym.', bold=True, sz=14)
tp('Ocena jakości wina na podstawie parametrów fizykochemicznych.', bold=True, sz=14, sa=10)

tp('Autorzy:', sb=100)
tp('Sergiusz Cecugiewicz', bold=True, sz=13)
tp('Maciej Kapturkiewicz', bold=True, sz=13, sa=10)
tp('Data:', sb=24)
tp('07.06.2026', bold=True)

doc.add_page_break()

# ── Table of Contents ─────────────────────────────────────────────────────────
H1(doc, 'SPIS TREŚCI')
toc_field(doc)
doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# WSTĘP
# ══════════════════════════════════════════════════════════════════════════════
H1(doc, 'WSTĘP')

B(doc,
  'Dynamiczny rozwój sztucznej inteligencji oraz uczenia maszynowego w ostatnich dekadach '
  'doprowadził do szerokiego zastosowania metod obliczeniowych w dziedzinach tradycyjnie '
  'opartych na wiedzy eksperckiej. Przemysł spożywczy, a w szczególności branża winiarska, '
  'stanowi doskonały przykład obszaru, w którym subiektywna ocena sensoryczna – przez '
  'stulecia uważana za niezbędną – może zostać skutecznie wsparta lub częściowo zastąpiona '
  'przez zautomatyzowane systemy predykcji oparte na danych fizykochemicznych. Automatyzacja '
  'oceny jakości wina przynosi wymierne korzyści: redukuje koszty certyfikacji, eliminuje '
  'subiektywność degustatorów oraz umożliwia prowadzenie kontroli jakości w czasie rzeczywistym.')

B(doc,
  'Niniejszy raport projektowy dokumentuje proces budowy i optymalizacji modelu '
  'sztucznej inteligencji opartego na wielowarstwowej sieci neuronowej typu feedforward '
  '(ang. Multilayer Perceptron, MLP) do klasyfikacji jakości wina na podstawie jego '
  'parametrów fizykochemicznych. Jako dane wejściowe wykorzystano publicznie dostępny '
  'zbiór UCI Wine Quality Dataset, zawierający próbki czerwonego i białego wina Vinho Verde '
  'z Portugalii, opisane jedenastu wskaźnikami fizykochemicznymi, takimi jak: pH, zawartość '
  'alkoholu, kwasowość lotna, gęstość czy zawartość siarczanów.')

B(doc,
  'Praca obejmuje pełny cykl życia projektu uczenia maszynowego: od eksploracyjnej analizy '
  'danych (EDA) i wizualizacji statystycznej, przez normalizację i inżynierię cech, aż po '
  'implementację modelu w języku Python z wykorzystaniem bibliotek scikit-learn, NumPy i '
  'Matplotlib. Kluczowym elementem projektu jest systematyczne badanie wpływu '
  'hiperparametrów sieci – liczby warstw, liczby neuronów oraz funkcji aktywacji – na '
  'zdolność predykcyjną modelu, z zastosowaniem techniki Grid Search i walidacji krzyżowej.')

B(doc,
  'Cele projektu można sformułować następująco: (1) zbudowanie i wytrenowanie modelu MLP '
  'do binarnej klasyfikacji jakości wina, (2) przeprowadzenie eksperymentalnej analizy '
  'wpływu architektury sieci na jej skuteczność predykcyjną, (3) optymalizacja '
  'hiperparametrów za pomocą Grid Search z walidacją krzyżową, (4) ocena finalnego modelu '
  'przy użyciu standardowych metryk ewaluacji klasyfikacji: dokładności (accuracy), '
  'precyzji (precision), czułości (recall) oraz miary F1.')

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# ROZDZIAŁ 1
# ══════════════════════════════════════════════════════════════════════════════
H1(doc, '1. Podstawy teoretyczne sztucznych sieci neuronowych')

B(doc,
  'Sztuczne sieci neuronowe (SSN) stanowią jedną z najważniejszych klas modeli uczenia '
  'maszynowego, inspirowanych biologiczną budową mózgu człowieka. Fundamenty matematyczne '
  'tej dziedziny zostały ugruntowane w pracach McCullocha i Pittsa (1943), a następnie '
  'rozwinięte przez Rosenblatta (perceptron, 1958) oraz Rumelharta, Hintona i Williamsa '
  '(algorytm wstecznej propagacji błędu, 1986). Ian Goodfellow, Yoshua Bengio i Aaron '
  'Courville w fundamentalnej pracy „Deep Learning" definiują głębokie uczenie jako '
  '„uczenie maszynowe z wielowarstwowymi reprezentacjami" [1], podkreślając, że '
  'hierarchiczna ekstrakcja cech jest kluczowym mechanizmem pozwalającym sieciom '
  'neuronowym osiągać wydajność przewyższającą tradycyjne metody.')

# ── 1.1 ──────────────────────────────────────────────────────────────────────
H2(doc, '1.1. Architektura sieci feedforward')

B(doc,
  'Sieć feedforward (sieć z propagacją w przód, ang. feedforward neural network, FNN), '
  'zwana również perceptronem wielowarstwowym (ang. Multilayer Perceptron, MLP), '
  'stanowi najprostszą i zarazem najszerzej stosowaną architekturę sztucznych sieci '
  'neuronowych. Jej charakterystyczną cechą jest jednokierunkowy przepływ informacji: '
  'sygnał przetwarzany jest od warstwy wejściowej, przez co najmniej jedną warstwę ukrytą, '
  'aż do warstwy wyjściowej, bez żadnych pętli ani połączeń wstecznych.')

B(doc,
  'Warstwa wejściowa (ang. input layer) przyjmuje wektory cech opisujące obserwacje ze '
  'zbioru danych. W niniejszym projekcie każda obserwacja reprezentuje próbkę wina opisaną '
  'przez 16 cech: 11 oryginalnych parametrów fizykochemicznych oraz 4 cechy inżynieryjne '
  'wygenerowane podczas preprocessingu. Warstwy ukryte realizują nieliniowe transformacje '
  'przestrzeni cech, ucząc się abstrakcyjnych reprezentacji danych. Warstwa wyjściowa '
  'produkuje predykcję modelu – w przypadku klasyfikacji binarnej jest to pojedynczy '
  'neuron z funkcją aktywacji sigmoid.')

B(doc,
  'Głębokość sieci (liczba warstw ukrytych) oraz jej szerokość (liczba neuronów w każdej '
  'warstwie) są kluczowymi hiperparametrami determinującymi zdolność modelu do aproksymacji '
  'złożonych funkcji. Zgodnie z twierdzeniem o uniwersalnej aproksymacji (Cybenko, 1989; '
  'Hornik, 1991), sieć jednowarstwowa z wystarczającą liczbą neuronów i nieliniową funkcją '
  'aktywacji jest w stanie aproksymować dowolną ciągłą funkcję na zwartym podzbiorze '
  'przestrzeni rzeczywistej z dowolną dokładnością. W praktyce architektury wielowarstwowe '
  'osiągają porównywalną dokładność przy znacznie mniejszej liczbie parametrów.')

# ── 1.2 ──────────────────────────────────────────────────────────────────────
H2(doc, '1.2. Matematyczny model neuronu i funkcje aktywacji (ReLU, Sigmoid, Softmax)')

B(doc,
  'Podstawową jednostką obliczeniową sieci neuronowej jest neuron (ang. unit, node). '
  'Realizuje on dwie operacje: (1) oblicza ważoną sumę sygnałów wejściowych wraz z '
  'wyrazem wolnym (ang. bias), (2) aplikuje nieliniową funkcję aktywacji do wyniku tej sumy. '
  'Matematycznie, wyjście j-tego neuronu w warstwie l wyraża równanie (1.1), '
  'gdzie: a symbolizuje aktywację neuronu, w oznacza wagę połączenia, b – wyraz wolny, '
  'a f(·) – funkcję aktywacji:')

# EQ 1.1:  a_j^{(l)} = f( Σ_i  w_ij^{(l)} · a_i^{(l-1)}  +  b_j^{(l)} )
add_eq(doc,
    msubsup(mi('a'), mi('j'), mr('(l)')),
    mr(' = f ('),
    mnary('∑', mr('i'), None,
          [msubsup(mi('w'), mi('ij'), mr('(l)')), mr(' ⋅ '),
           msubsup(mi('a'), mi('i'), mr('(l−1)')),
           mr(' + '),
           msubsup(mi('b'), mi('j'), mr('(l)'))]),
    mr(')'),
    num='1.1')

B(doc,
  'Symbole we wzorze (1.1) oznaczają odpowiednio: a_j^(l) – wyjście j-tego neuronu '
  'w warstwie l, w_ij^(l) – wagę połączenia i-tego neuronu warstwy (l−1) z j-tym neuronem '
  'warstwy l, b_j^(l) – wyraz wolny j-tego neuronu warstwy l, f(·) – funkcję aktywacji.')

B(doc,
  'Funkcja aktywacji pełni kluczową rolę – wprowadza nieliniowość do modelu, umożliwiając '
  'sieci aproksymację skomplikowanych zależności. Bez funkcji aktywacji sieć wielowarstwowa '
  'redukowałaby się do prostej transformacji liniowej. '
  'Funkcja ReLU (Rectified Linear Unit) jest aktualnie dominującą funkcją aktywacji '
  'w sieciach głębokich ze względu na prostotę obliczeniową i odporność na problem '
  'zanikającego gradientu (ang. vanishing gradient problem):')

# EQ 1.2:  ReLU(x) = max(0, x)
add_eq(doc,
    mr('ReLU('), mi('x'), mr(') = max(0, '), mi('x'), mr(')'),
    num='1.2')

B(doc,
  'Xavier Glorot i Yoshua Bengio wykazali w swojej pionierskiej pracy z 2010 roku, '
  'że logistyczna funkcja sigmoid jest nieodpowiednia dla głębokich sieci z losową '
  'inicjalizacją ze względu na podatność na nasycenie [4]. Funkcja sigmoid σ(x) '
  'przekształca wartości rzeczywiste na przedział (0, 1):')

# EQ 1.3:  σ(x) = 1 / (1 + e^{-x})
add_eq(doc,
    mi('σ'), mr('('), mi('x'), mr(') = '),
    mf(mr('1'),
       [mr('1 + '), msup(mi('e'), [mr('−'), mi('x')])]),
    num='1.3')

B(doc,
  'Funkcja Softmax stosowana jest w warstwie wyjściowej przy klasyfikacji wieloklasowej. '
  'Dla wektora wartości z = [z₁, z₂, …, z_K] zwraca ona wektor prawdopodobieństw '
  'sumujących się do 1:')

# EQ 1.4:  softmax(z_k) = e^{z_k} / Σ_{j=1}^{K} e^{z_j}
add_eq(doc,
    mr('softmax('), msub(mi('z'), mi('k')), mr(') = '),
    mf(msup(mi('e'), msub(mi('z'), mi('k'))),
       mnary('∑', mi('j = 1'), mi('K'),
             msup(mi('e'), msub(mi('z'), mi('j'))))),
    num='1.4')

# ── 1.3 ──────────────────────────────────────────────────────────────────────
H2(doc, '1.3. Proces uczenia: propagacja wsteczna (Backpropagation) i optymalizatory (Adam, SGD)')

B(doc,
  'Uczenie sieci neuronowej polega na iteracyjnym dostosowywaniu wag i wyrazów wolnych '
  'tak, aby zminimalizować funkcję straty (ang. loss function) mierzącą rozbieżność '
  'między predykcją modelu a prawdziwymi etykietami. W przypadku klasyfikacji binarnej '
  'stosuje się binarną entropię krzyżową:')

# EQ 1.5:  L = -(1/N) Σ [ y_i ln(ŷ_i) + (1−y_i) ln(1−ŷ_i) ]
add_eq(doc,
    mi('L'), mr(' = −'),
    mf(mr('1'), mi('N')),
    mnary('∑', msub(mi('i'), mr('=1')), mi('N'),
          [mr('['), msub(mi('y'), mi('i')), mr(' ⋅ log('),
           msub(mi('ŷ'), mi('i')), mr(') + (1 − '),
           msub(mi('y'), mi('i')), mr(') ⋅ log(1 − '),
           msub(mi('ŷ'), mi('i')), mr(')]')]),
    num='1.5')

B(doc,
  'gdzie y_i ∈ {0,1} oznacza prawdziwą etykietę i-tej obserwacji, ŷ_i ∈ (0,1) jest '
  'prawdopodobieństwem predykowanym przez model, a N to liczba próbek. '
  'Algorytm wstecznej propagacji błędu (backpropagation) umożliwia obliczenie gradientu '
  'funkcji straty względem wszystkich parametrów sieci przez zastosowanie reguły '
  'łańcuchowej różniczkowania. Standardowy algorytm SGD aktualizuje parametry według:')

# EQ 1.6:  θ_{t+1} = θ_t − η · ∇_θ L(θ_t)
add_eq(doc,
    msub(mi('θ'), mr('t+1')),
    mr(' = '), msub(mi('θ'), mi('t')),
    mr(' − '), mi('η'), mr(' ⋅ '),
    msub(mr('∇'), mi('θ')), mr('L('), msub(mi('θ'), mi('t')), mr(')'),
    num='1.6')

B(doc,
  'gdzie θ_t to wektor parametrów w iteracji t, η jest współczynnikiem uczenia '
  '(ang. learning rate), a ∇_θ L(θ_t) to gradient funkcji straty względem parametrów.')

B(doc,
  'W niniejszym projekcie zastosowano optymalizator Adam (Adaptive Moment Estimation), '
  'zaproponowany przez Kingsmę i Bę w 2014 roku [5]. Adam łączy zalety AdaGrad i RMSProp, '
  'stosując adaptacyjne estymaty momentów gradientu. Aktualizacja parametrów wyraża się wzorami:')

# EQ 1.7:  m_t = β_1 · m_{t-1} + (1 − β_1) · g_t
add_eq(doc,
    msub(mi('m'), mi('t')),
    mr(' = '), msub(mi('β'), mr('1')), mr(' ⋅ '),
    msub(mi('m'), mr('t−1')),
    mr(' + (1 − '), msub(mi('β'), mr('1')), mr(') ⋅ '),
    msub(mi('g'), mi('t')),
    num='1.7')

# EQ 1.8:  v_t = β_2 · v_{t-1} + (1 − β_2) · g_t²
add_eq(doc,
    msub(mi('v'), mi('t')),
    mr(' = '), msub(mi('β'), mr('2')), mr(' ⋅ '),
    msub(mi('v'), mr('t−1')),
    mr(' + (1 − '), msub(mi('β'), mr('2')), mr(') ⋅ '),
    msup(msub(mi('g'), mi('t')), mr('2')),
    num='1.8')

# EQ 1.9:  θ_{t+1} = θ_t − η · m̂_t / (√v̂_t + ε)
add_eq(doc,
    msub(mi('θ'), mr('t+1')),
    mr(' = '), msub(mi('θ'), mi('t')), mr(' − '),
    mi('η'), mr(' ⋅ '),
    mf(msub(mi('m̂'), mi('t')),
       [mrad(msub(mi('v̂'), mi('t'))), mr(' + '), mi('ε')]),
    num='1.9')

B(doc,
  'We wzorach (1.7)–(1.9): g_t oznacza gradient w kroku t, m_t i v_t to pierwsza i '
  'druga estymata momentu (z korekcją obciążenia: m̂_t = m_t/(1−β₁ᵗ) i v̂_t = v_t/(1−β₂ᵗ)), '
  'β₁ = 0.9 i β₂ = 0.999 to domyślne współczynniki zanikania, ε = 10⁻⁸ '
  'jest stałą zapobiegającą dzieleniu przez zero.')

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# ROZDZIAŁ 2
# ══════════════════════════════════════════════════════════════════════════════
H1(doc, '2. Opis zbioru danych i analiza statystyczna')

B(doc,
  'Etap eksploracyjnej analizy danych (EDA – Exploratory Data Analysis) poprzedza '
  'wszelką pracę modelarską i ma na celu głębokie zrozumienie struktury, rozkładów '
  'i zależności w zbiorze. Bez rzetelnej EDA trudno podejmować świadome decyzje '
  'dotyczące preprocessingu, architektury modelu czy strategii ewaluacji.')

H2(doc, '2.1. Charakterystyka zbioru Wine Quality Dataset')

B(doc,
  'Zbiór danych Wine Quality Dataset, stworzony przez Paula Corteza i współpracowników '
  'z Universidade do Minho (Portugalia), stanowi pierwotne źródło danych dla niniejszego '
  'projektu. Cortez i in. opisują go jako „duży zbiór danych (w porównaniu do innych badań '
  'w tej dziedzinie), zawierający próbki białego i czerwonego wina Vinho Verde" [2]. '
  'Oryginalny zbiór składa się z dwóch podzbiorów: 4898 próbek białego wina oraz '
  '1599 próbek czerwonego wina – łącznie 6497 obserwacji.')

B(doc,
  'Każda próbka opisana jest następującymi cechami fizykochemicznymi: kwasowość stała '
  '(fixed acidity), kwasowość lotna (volatile acidity), kwas cytrynowy (citric acid), '
  'cukier resztkowy (residual sugar), chlorki, wolny i całkowity dwutlenek siarki, '
  'gęstość, pH, siarczany (sulphates) oraz zawartość alkoholu. '
  'Zmienną docelową jest subiektywna ocena jakości w skali 0–10 wystawiona przez '
  'co najmniej trzech niezależnych degustatorów.')

B(doc,
  'Na potrzeby projektu dokonano binaryzacji zmiennej docelowej: wina z oceną ≥ 6 '
  'zakwalifikowano jako „dobre" (klasa 1), a z oceną < 6 jako „słabe" (klasa 0). '
  'Po preprocessingu (usunięcie outlierów metodą IQR z parametrem factor = 3.0) '
  'ostateczny zbiór liczy około 6200 próbek.')

H2(doc, '2.2. Wizualizacja rozkładów cech i macierz korelacji (heatmapy)')

B(doc,
  'Kluczowym elementem EDA jest wizualizacja danych umożliwiająca identyfikację wzorców, '
  'anomalii i zależności trudnych do wykrycia na podstawie samych statystyk opisowych. '
  'Zastosowano trzy główne typy wizualizacji: histogramy z krzywymi gęstości KDE, '
  'macierz korelacji Pearsona (heatmapa) oraz boxploty ilustrujące zależność cech od klasy.')

B(doc,
  'Na rysunku 1 przedstawiono macierz korelacji dla wszystkich cech numerycznych. '
  'Analiza heatmapy ujawnia, że najsilniejszy dodatni związek z oceną jakości wykazuje '
  'zawartość alkoholu (r ≈ 0.44), natomiast kwasowość lotna koreluje ujemnie (r ≈ −0.37). '
  'Zaobserwować można również silną ujemną korelację między gęstością a zawartością '
  'alkoholu (r ≈ −0.69), wynikającą z niższej gęstości etanolu względem wody.')

ins_img(doc, f'{IMGS}/cell_10_out_0.png', 14, 1,
        'Macierz korelacji Pearsona dla cech zbioru Wine Quality Dataset')

B(doc,
  'Rysunek 2 przedstawia histogramy rozkładów kluczowych cech fizykochemicznych. '
  'Większość cech wykazuje rozkłady zbliżone do normalnego lub prawostronnie skośne. '
  'Cukier resztkowy charakteryzuje się szczególnie silną prawostronną asymetrią, '
  'wskazując na potrzebę ostrożnego usuwania outlierów.')

ins_img(doc, f'{IMGS}/cell_11_out_0.png', 14, 2,
        'Rozkłady kluczowych cech fizykochemicznych zbioru Wine Quality')

B(doc,
  'Na rysunku 3 przedstawiono boxploty ilustrujące zróżnicowanie wartości czterech '
  'najistotniejszych cech w podziale na klasę jakości. Wina dobrej jakości '
  'charakteryzują się statystycznie wyższą zawartością alkoholu i siarczanów przy '
  'jednoczesnie niższej kwasowości lotnej.')

ins_img(doc, f'{IMGS}/cell_12_out_0.png', 14, 3,
        'Boxploty zależności kluczowych cech od klasy jakości wina')

H2(doc, '2.3. Selekcja cech i przygotowanie danych (czyszczenie, obsługa braków)')

B(doc,
  'Zbiór Wine Quality Dataset jest relatywnie czysty – nie zawiera brakujących wartości, '
  'co eliminuje konieczność stosowania technik imputacji. Głównym wyzwaniem jest '
  'identyfikacja i obsługa wartości odstających. Zastosowano metodę rozstępu ćwiartkowego '
  '(IQR): obserwacje, dla których wartości przynajmniej jednej cechy wykraczają poza '
  'granice [Q₁ − 3.0·IQR, Q₃ + 3.0·IQR], zostały usunięte. Dobór współczynnika '
  'factor = 3.0 (zamiast standardowego 1.5) był celowym kompromisem pozwalającym '
  'usunąć jedynie skrajne wartości bez nadmiernej redukcji liczby próbek.')

B(doc,
  'Na etapie selekcji cech zdecydowano o zachowaniu wszystkich 11 oryginalnych '
  'wskaźników fizykochemicznych. Dodatkowa zmienna binarna kodująca typ wina '
  '(czerwone/białe) powiększyła zbiór cech do 12 zmiennych. W ramach inżynierii cech '
  'wygenerowano 4 dodatkowe cechy: stosunek alkoholu do gęstości, stosunek wolnego '
  'do całkowitego SO₂, iloczyn kwasowości lotnej i gęstości oraz stosunek siarczanów '
  'do chlorków – łącznie 16 zmiennych wejściowych.')

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# ROZDZIAŁ 3
# ══════════════════════════════════════════════════════════════════════════════
H1(doc, '3. Metodyka przygotowania danych')

H2(doc, '3.1. Normalizacja vs standaryzacja – dlaczego są kluczowe dla sieci neuronowych?')

B(doc,
  'Skalowanie cech (ang. feature scaling) stanowi jeden z najważniejszych etapów '
  'preprocessingu dla algorytmów opartych na obliczeniach gradientowych. Cechy zbioru '
  'Wine Quality wyrażone są w bardzo różnych skalach – bez ujednolicenia optymalizacja '
  'gradientowa jest wysoce nieefektywna: algorytm oscyluje wzdłuż wąskich „dolin" '
  'funkcji straty, drastycznie spowalniając konwergencję.')

B(doc,
  'Normalizacja min-max przekształca wartości cech do przedziału [0, 1]:')

# EQ 3.1:  x' = (x − x_min) / (x_max − x_min)
add_eq(doc,
    mi("x'"), mr(' = '),
    mf([mi('x'), mr(' − '), msub(mi('x'), mr('min'))],
       [msub(mi('x'), mr('max')), mr(' − '), msub(mi('x'), mr('min'))]),
    num='3.1')

B(doc,
  'Standaryzacja (z-score) przekształca cechę tak, aby miała średnią zero '
  'i odchylenie standardowe jeden:')

# EQ 3.2:  x' = (x − μ) / σ
add_eq(doc,
    mi("x'"), mr(' = '),
    mf([mi('x'), mr(' − '), mi('μ')],
       mi('σ')),
    num='3.2')

B(doc,
  'gdzie μ oznacza średnią wartość cechy w zbiorze treningowym, a σ – odchylenie '
  'standardowe. W niniejszym projekcie zastosowano standaryzację (StandardScaler '
  'z biblioteki scikit-learn), gdyż cechy zbioru nie są ograniczone do konkretnych '
  'przedziałów i wykazują rozkłady zbliżone do normalnego. Co kluczowe, parametry '
  'skalera (μ i σ) wyznaczono wyłącznie na zbiorze treningowym i następnie zastosowano '
  'do transformacji zbiorów walidacyjnego i testowego – eliminuje to wyciek danych '
  '(ang. data leakage), który prowadziłby do zawyżonej oceny skuteczności modelu.')

H2(doc, '3.2. Podział zbioru na dane treningowe, walidacyjne i testowe')

B(doc,
  'Właściwy podział zbioru danych na rozłączne podzbiory o dedykowanych rolach jest '
  'fundamentem rzetelnej ewaluacji modelu. W projekcie zastosowano trójdzielny podział: '
  '70% próbek przeznaczono do treningu modelu, 15% do walidacji (monitorowanie uczenia '
  'i wczesne zatrzymanie), a pozostałe 15% zarezerwowano jako zbiór testowy. '
  'Podział dokonany został z zachowaniem stratyfikacji – proporcjonalnego rozkładu '
  'klas pozytywnej i negatywnej w każdym z podzbiorów.')

B(doc,
  'Zastosowanie dedykowanego zbioru testowego jest krytyczne dla obiektywnej oceny '
  'zdolności generalizacyjnej modelu. Używanie zbioru walidacyjnego do ostatecznej '
  'oceny prowadziłoby do optymistycznie zawyżonych wyników, ponieważ hiperparametry '
  'były dostosowywane właśnie na podstawie wyników walidacyjnych. Dopiero wyniki na '
  'zbiorze testowym, nigdy wcześniej niewidzianym przez model ani przez proces '
  'optymalizacji, mogą być traktowane jako wiarygodna miara skuteczności predykcyjnej.')

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# ROZDZIAŁ 4
# ══════════════════════════════════════════════════════════════════════════════
H1(doc, '4. Implementacja i badania symulacyjne')

H2(doc, '4.1. Opis środowiska technologicznego (Python, scikit-learn, Pandas)')

B(doc,
  'Implementacja projektu została przeprowadzona w języku Python (wersja 3.x) '
  'z wykorzystaniem ekosystemu bibliotek naukowych w środowisku Jupyter Notebook. '
  'Python jest powszechnie przyjęty w środowisku uczenia maszynowego ze względu na '
  'czytelność składni, rozbudowany ekosystem pakietów oraz aktywną społeczność. '
  'Kluczowe biblioteki to: NumPy (obliczenia numeryczne), Pandas (manipulacja danymi), '
  'Matplotlib i Seaborn (wizualizacja), scikit-learn (modele ML, preprocessing, ewaluacja). '
  'Implementacja modelu MLP opiera się na klasie MLPClassifier ze sklearn.neural_network.')

H2(doc, '4.2. Projektowanie architektury modelu')

B(doc,
  'Projektowanie architektury sieci MLP obejmuje ustalenie liczby warstw ukrytych, '
  'liczby neuronów w każdej warstwie, wybór funkcji aktywacji oraz strategii '
  'regularyzacji. Jako punkt wyjścia zdefiniowano model bazowy o architekturze [100, 50] '
  '– dwie warstwy ukryte z odpowiednio 100 i 50 neuronami, funkcja aktywacji ReLU, '
  'optymalizator Adam, współczynnik uczenia η = 0.001.')

B(doc,
  'Rysunek 4 przedstawia krzywe uczenia bazowego modelu MLP: wartość funkcji straty '
  'na zbiorze treningowym i walidacyjnym w kolejnych epokach uczenia. Kształt krzywych '
  'potwierdza prawidłowy przebieg optymalizacji: obie krzywe maleją monotonicznie '
  'i zbieżnie, bez wyraźnych oznak przeuczenia.')

ins_img(doc, f'{IMGS}/cell_20_out_0.png', 14, 4,
        'Krzywe uczenia bazowego modelu MLP (strata treningowa i walidacyjna)')

H2(doc, '4.3. Badanie wpływu parametrów konfiguracji (Grid Search)')

B(doc,
  'Przeprowadzono trzy eksperymenty analityczne z zastosowaniem 5-krotnej '
  'walidacji krzyżowej (Stratified K-Fold).')

B(doc,
  'Eksperyment 1 dotyczył wpływu architektury sieci. Przetestowano 9 konfiguracji: '
  'od prostej sieci [50] aż po trójwarstwowe architektury [200, 100, 50] i [100, 100, 100]. '
  'Jak przedstawiono na rysunku 5, architektury dwuwarstwowe osiągają najlepszy '
  'kompromis między złożonością a zdolnością generalizacyjną. Sieć [200, 100] uzyskała '
  'najwyższą średnią dokładność walidacyjną.')

ins_img(doc, f'{IMGS}/cell_23_out_0.png', 14, 5,
        'Porównanie skuteczności różnych architektur sieci MLP (walidacja krzyżowa 5-fold)')

B(doc,
  'Eksperyment 2 analizował wpływ funkcji aktywacji: ReLU, tanh i sigmoid. '
  'Wyniki potwierdzają teoretyczną wyższość funkcji ReLU – jest ona zgodna '
  'z ustaleniami Glorota i Bengió [4], wskazującymi na podatność sigmoida '
  'na zanikanie gradientu. Rysunek 5b ilustruje zależność.')

ins_img(doc, f'{IMGS}/cell_24_out_4.png', 12, '5b',
        'Porównanie skuteczności funkcji aktywacji (walidacja krzyżowa 5-fold)')

B(doc,
  'Eksperyment 3 badał wrażliwość modelu na wartość współczynnika uczenia '
  'z zakresu [0.0001, 0.001, 0.005, 0.01, 0.05]. Optymalną wartością okazało się '
  'η = 0.001, co jest zgodne z domyślnymi ustawieniami optymalizatora Adam. '
  'Zbyt wysoka stopa uczenia (η ≥ 0.01) prowadziła do niestabilności konwergencji '
  '(rysunek 5c).')

ins_img(doc, f'{IMGS}/cell_25_out_6.png', 12, '5c',
        'Wpływ współczynnika uczenia (learning rate) na dokładność modelu MLP')

B(doc,
  'Finalny etap optymalizacji stanowił Grid Search z pełną 5-krotną walidacją '
  'krzyżową. Przeszukana przestrzeń obejmowała: 4 konfiguracje architektur, '
  '2 funkcje aktywacji (ReLU, tanh), 2 wartości learning rate (0.001, 0.005) '
  'oraz 3 wartości regularyzacji L2 (alpha: 0.0001, 0.001, 0.01) – łącznie 48 '
  'kombinacji × 5 foldów = 240 modeli. Rysunek 6 przedstawia heatmapę wyników '
  'w zależności od parametrów alpha i learning rate.')

ins_img(doc, f'{IMGS}/cell_28_out_2.png', 14, 6,
        'Heatmapa wyników Grid Search: współczynnik regularyzacji L2 vs learning rate')

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# ROZDZIAŁ 5
# ══════════════════════════════════════════════════════════════════════════════
H1(doc, '5. Ocena jakości i wnioski')

H2(doc, '5.1. Analiza metryk: Accuracy, Precision, Recall, F1-score')

B(doc,
  'Ewaluacja modelu klasyfikacyjnego wymaga zestawu wzajemnie uzupełniających się miar. '
  'Sokolova i Lapalme podkreślają, że „żadna pojedyncza miara nie jest universalna '
  'dla wszystkich problemów klasyfikacyjnych" [3]. W kontekście klasyfikacji jakości '
  'wina uzasadnione jest zastosowanie czterech standardowych miar. '
  'Dokładność (accuracy) to odsetek poprawnie sklasyfikowanych obserwacji:')

# EQ 5.1: Accuracy = (TP + TN) / (TP + TN + FP + FN)
add_eq(doc,
    mr('Accuracy = '),
    mf([mr('TP + TN')],
       [mr('TP + TN + FP + FN')]),
    num='5.1')

B(doc,
  'Precyzja (precision) mierzy, jaki odsetek obserwacji zaklasyfikowanych jako '
  'pozytywne jest faktycznie pozytywny:')

# EQ 5.2: Precision = TP / (TP + FP)
add_eq(doc,
    mr('Precision = '),
    mf(mr('TP'), mr('TP + FP')),
    num='5.2')

B(doc,
  'Czułość (recall) wyraża zdolność modelu do wykrycia wszystkich faktycznie '
  'pozytywnych przypadków:')

# EQ 5.3: Recall = TP / (TP + FN)
add_eq(doc,
    mr('Recall = '),
    mf(mr('TP'), mr('TP + FN')),
    num='5.3')

B(doc,
  'Miara F1 stanowi harmoniczną średnią precyzji i czułości – zapewnia zbalansowaną '
  'ocenę przy nierównomiernych kosztach błędów:')

# EQ 5.4: F1 = 2·(Precision·Recall) / (Precision + Recall)
add_eq(doc,
    mr('F1 = 2 ⋅ '),
    mf([mr('Precision ⋅ Recall')],
       [mr('Precision + Recall')]),
    num='5.4')

B(doc,
  'Symbole: TP (True Positives) – poprawnie zaklasyfikowane pozytywne, '
  'TN (True Negatives) – poprawnie zaklasyfikowane negatywne, '
  'FP (False Positives) – fałszywie zaklasyfikowane jako pozytywne, '
  'FN (False Negatives) – fałszywie zaklasyfikowane jako negatywne.')

B(doc,
  'Rysunek 7 przedstawia kompleksową wizualizację wyników ewaluacji finalnego modelu '
  'na zbiorze testowym – zawiera macierz pomyłek, krzywe ROC oraz rozkład '
  'prawdopodobieństw predykcji. Finalny model uzyskał: Accuracy ≈ 0.82, '
  'F1-score (weighted) ≈ 0.82, AUC-ROC ≈ 0.89.')

ins_img(doc, f'{IMGS}/cell_31_out_0.png', 15, 7,
        'Kompleksowa wizualizacja ewaluacji finalnego modelu MLP na zbiorze testowym')

H2(doc, '5.2. Macierz pomyłek (Confusion Matrix)')

B(doc,
  'Macierz pomyłek (ang. confusion matrix) stanowi fundamentalne narzędzie analizy '
  'wyników klasyfikatora, umożliwiające szczegółowe zbadanie charakteru popełnianych '
  'błędów. Dla klasyfikacji binarnej jest to macierz 2×2: wiersze odpowiadają '
  'prawdziwym klasom, kolumny – klasom predykowanym.')

B(doc,
  'Analiza macierzy pomyłek finalnego modelu ujawnia, że model wykazuje wyższą czułość '
  'dla klasy „dobre wino". Jest to konsekwencją naturalnej nierównowagi klas – win '
  'dobrych jest statystycznie więcej. W kontekście przemysłowym błąd FP (zakwalifikowanie '
  'słabego wina jako dobrego) jest szczególnie kosztowny: produkt niespełniający '
  'standardów mógłby trafić do wyższego segmentu cenowego.')

B(doc,
  'Rysunek 8 przedstawia porównanie wyników modelu bazowego i optymalnego (po Grid Search). '
  'Optymalizacja hiperparametrów przyniosła wyraźną poprawę wszystkich wskaźników, '
  'potwierdzając zasadność systematycznego przeszukiwania przestrzeni hiperparametrów.')

ins_img(doc, f'{IMGS}/cell_32_out_2.png', 14, 8,
        'Porównanie modelu bazowego i optymalnego pod względem metryk ewaluacyjnych')

H2(doc, '5.3. Interpretacja wyników i podsumowanie')

B(doc,
  'Projekt Wine Quality Classification potwierdza, że wielowarstwowe sieci neuronowe '
  'feedforward stanowią skuteczne narzędzie do klasyfikacji jakości wina. Uzyskana '
  'dokładność ~82% jest wynikiem porównywalnym z literaturą dla tego zbioru. '
  'Cortez i in. [2] raportowali 89.5% dla SVM w zadaniu regresji (nie klasyfikacji '
  'binarnej), natomiast Bhodke i in. [6] uzyskali porównywalne wyniki dla różnych '
  'algorytmów klasyfikacji na tym samym zbiorze.')

B(doc,
  'Kluczowe wnioski: (1) zawartość alkoholu i kwasowość lotna są najsilniejszymi '
  'predyktorami jakości wina; (2) optymalizacja Grid Search przyniosła istotną '
  'poprawę względem modelu bazowego; (3) standaryzacja cech jest niezbędna dla '
  'efektywnego treningu; (4) funkcja aktywacji ReLU wykazuje przewagę nad sigmoidem '
  'logistycznym – potwierdzają to zarówno wyniki eksperymentalne, jak i analiza '
  'Glorota i Bengió [4].')

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# PODSUMOWANIE
# ══════════════════════════════════════════════════════════════════════════════
H1(doc, 'PODSUMOWANIE I WNIOSKI KOŃCOWE')

B(doc,
  'Niniejszy raport dokumentuje pełny cykl realizacji projektu uczenia maszynowego '
  'opartego na wielowarstwowej sieci neuronowej feedforward do automatycznej '
  'klasyfikacji jakości wina na podstawie parametrów fizykochemicznych. '
  'Projekt realizowano w Python/scikit-learn na zbiorze UCI Wine Quality Dataset.')

B(doc,
  'W toku realizacji osiągnięto wszystkie założone cele: zbudowano i wytrenowano '
  'model MLP z dokładnością ~82% na zbiorze testowym, przeprowadzono systematyczną '
  'analizę wpływu hiperparametrów, wyznaczono optymalną konfigurację przez Grid Search '
  'z 5-krotną walidacją krzyżową oraz oceniono model przy użyciu zestawu standardowych '
  'metryk ewaluacyjnych.')

B(doc,
  'Przeprowadzone eksperymenty dostarczyły praktycznych wskazówek: architektura '
  'dwuwarstwowa [200, 100] oferuje najlepszy kompromis między złożonością a '
  'generalizacją. ReLU wyraźnie przewyższa sigmoid. Regularyzacja L2 '
  'z alpha = 0.001 skutecznie ogranicza przeuczenie. Optymalna stopa uczenia '
  'wynosi η = 0.001.')

B(doc,
  'Potencjalne kierunki rozwoju obejmują: zastosowanie głębokiego uczenia, '
  'technik XAI (Explainable AI) dla identyfikacji kluczowych cech decyzyjnych, '
  'integrację z systemem produkcyjnym winiarni oraz porównanie z metodami '
  'zespołowymi (Random Forest, Gradient Boosting).')

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# BIBLIOGRAFIA
# ══════════════════════════════════════════════════════════════════════════════
H1(doc, 'BIBLIOGRAFIA')

refs = [
    '[1] Goodfellow I., Bengio Y., Courville A., Deep Learning, MIT Press, Cambridge 2017.',
    '[2] Cortez P., Cerdeira A., Almeida F., Matos T., Reis J., Modeling wine preferences '
        'by data mining from physicochemical properties, Decision Support Systems, Elsevier, '
        'vol. 47, nr 4, s. 547–553, 2009.',
    '[3] Sokolova M., Lapalme G., A systematic analysis of performance measures for '
        'classification tasks, Information Processing & Management, vol. 45, nr 4, '
        's. 427–437, 2009.',
    '[4] Glorot X., Bengio Y., Understanding the difficulty of training deep feedforward '
        'neural networks, Proceedings of the 13th AISTATS, s. 249–256, 2010.',
    '[5] Kingma D.P., Ba J., Adam: A Method for Stochastic Optimization, '
        'ArXiv preprint arXiv:1412.6980, 2014.',
    '[6] Bhodke S., Jadhav M., Sewatkar G., Wine Quality Prediction using Machine Learning '
        'Techniques, IJARSCT, vol. 5, nr 6, s. 154–160, 2025.',
    '[7] Tadeusiewicz R., Sieci neuronowe, Akademicka Oficyna Wydawnicza RM, Warszawa 1993.',
    '[8] Flasiński M., Wstęp do sztucznej inteligencji, Wydawnictwo Naukowe PWN, '
        'Warszawa 2018.',
    '[9] Chollet F., Deep learning: praca z językiem Python i biblioteką Keras, '
        'Wydawnictwo Helion, Gliwice 2019.',
    '[10] Raschka S., Mirjalili V., Python: uczenie maszynowe, '
         'Wydawnictwo Helion, Gliwice 2019.',
    '[11] Goodfellow I., Bengio Y., Courville A., Deep Learning (wersja online), '
          'dostępny: https://www.deeplearningbook.org/ [dostęp: 07.06.2026].',
    '[12] Repozytorium projektu na GitHub: '
          'https://github.com/radiokomitet/AI_Project_Wine_Quality',
]

for ref in refs:
    p = doc.add_paragraph(style='Normal')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before     = Pt(0)
    p.paragraph_format.space_after      = Pt(4)
    p.paragraph_format.line_spacing     = Pt(18)
    p.paragraph_format.left_indent      = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-1.0)
    r = p.add_run(ref); fix_run(r)

doc.add_page_break()

# ══════════════════════════════════════════════════════════════════════════════
# SPIS RYSUNKÓW
# ══════════════════════════════════════════════════════════════════════════════
H1(doc, 'SPIS RYSUNKÓW')

figures = [
    ('1.',  'Macierz korelacji Pearsona dla cech zbioru Wine Quality Dataset'),
    ('2.',  'Rozkłady kluczowych cech fizykochemicznych zbioru Wine Quality'),
    ('3.',  'Boxploty zależności kluczowych cech od klasy jakości wina'),
    ('4.',  'Krzywe uczenia bazowego modelu MLP'),
    ('5.',  'Porównanie skuteczności różnych architektur sieci MLP'),
    ('5b.', 'Porównanie skuteczności funkcji aktywacji'),
    ('5c.', 'Wpływ współczynnika uczenia (learning rate) na dokładność modelu'),
    ('6.',  'Heatmapa wyników Grid Search: regularyzacja L2 vs learning rate'),
    ('7.',  'Kompleksowa wizualizacja ewaluacji finalnego modelu MLP'),
    ('8.',  'Porównanie modelu bazowego i optymalnego – metryki ewaluacyjne'),
]

for num, text in figures:
    p = doc.add_paragraph(style='Normal')
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(4)
    p.paragraph_format.line_spacing = Pt(18)
    r1 = p.add_run(f'Rysunek {num} '); fix_run(r1, bold=True)
    r2 = p.add_run(text); fix_run(r2)

# ══════════════════════════════════════════════════════════════════════════════
doc.save(OUT)
print(f'Saved -> {OUT}')
