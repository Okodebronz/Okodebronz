"""
Generate O_Novo_Coracao.pptx - Sermon presentation PowerPoint file.
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import copy

# Color constants
DARK_BG = RGBColor(10, 10, 26)
GOLD = RGBColor(212, 160, 23)
PURPLE = RGBColor(167, 139, 250)
WHITE = RGBColor(255, 255, 255)
LIGHT_GRAY = RGBColor(220, 220, 230)
AMBER = RGBColor(245, 190, 50)


def set_slide_background(slide, color):
    """Set the background color of a slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_text_box(slide, left, top, width, height):
    """Add a text box to a slide."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    return txBox.text_frame


def add_paragraph(text_frame, text, font_size=18, color=WHITE, bold=False,
                  italic=False, alignment=PP_ALIGN.LEFT, space_before=0,
                  space_after=0, first=False):
    """Add a paragraph to a text frame."""
    if first:
        p = text_frame.paragraphs[0]
    else:
        p = text_frame.add_paragraph()
    p.text = text
    p.font.size = Pt(font_size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.italic = italic
    p.alignment = alignment
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    return p


def add_rich_paragraph(text_frame, runs, alignment=PP_ALIGN.LEFT,
                       space_before=0, space_after=0, first=False):
    """Add a paragraph with multiple runs of different formatting."""
    if first:
        p = text_frame.paragraphs[0]
    else:
        p = text_frame.add_paragraph()
    p.alignment = alignment
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    for run_data in runs:
        run = p.add_run()
        run.text = run_data.get('text', '')
        run.font.size = Pt(run_data.get('size', 18))
        run.font.color.rgb = run_data.get('color', WHITE)
        run.font.bold = run_data.get('bold', False)
        run.font.italic = run_data.get('italic', False)
    return p


def create_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Use blank layout
    blank_layout = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1 - Title Slide
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(1), Inches(1.5), Inches(11.333), Inches(1.5))
    tf.word_wrap = True
    add_paragraph(tf, "O Novo Coracao Que Voce Nao Pediu", font_size=44,
                  color=GOLD, bold=True, alignment=PP_ALIGN.CENTER, first=True)

    tf2 = add_text_box(slide, Inches(1), Inches(3.2), Inches(11.333), Inches(0.8))
    tf2.word_wrap = True
    add_paragraph(tf2, "Ezequiel 36:26", font_size=28, color=PURPLE,
                  bold=True, alignment=PP_ALIGN.CENTER, first=True)

    tf3 = add_text_box(slide, Inches(2), Inches(4.3), Inches(9.333), Inches(2))
    tf3.word_wrap = True
    add_paragraph(tf3,
                  '"Dar-vos-ei coracao novo e porei dentro de vos espirito novo; '
                  'tirarei de vos o coracao de pedra e vos darei coracao de carne."',
                  font_size=20, color=LIGHT_GRAY, italic=True,
                  alignment=PP_ALIGN.CENTER, first=True)

    # =========================================================================
    # SLIDE 2 - Introducao
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.5), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "Introducao", font_size=40, color=GOLD, bold=True,
                  alignment=PP_ALIGN.LEFT, first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(1.8), Inches(11.733), Inches(4.5))
    tf2.word_wrap = True
    add_paragraph(tf2,
                  "Um homem descobriu uma doenca grave no coracao enquanto se sentia "
                  "completamente normal. A dor revelou a doenca escondida.",
                  font_size=20, color=WHITE, alignment=PP_ALIGN.LEFT, first=True,
                  space_after=12)
    add_paragraph(tf2,
                  "Espiritualmente, muitas pessoas vivem da mesma forma. "
                  "Acham que estao bem porque nao sentem nada.",
                  font_size=20, color=WHITE, alignment=PP_ALIGN.LEFT,
                  space_after=24)
    add_paragraph(tf2,
                  "Deus nao veio apenas melhorar o velho coracao. "
                  "Ele veio substituir o coracao.",
                  font_size=22, color=GOLD, bold=True, alignment=PP_ALIGN.CENTER,
                  space_before=12)

    # =========================================================================
    # SLIDE 3 - O Problema
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.3), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "1. O Problema Que Nao Sabiamos Que Tinhamos",
                  font_size=36, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(1.5), Inches(11.733), Inches(5.5))
    tf2.word_wrap = True
    add_rich_paragraph(tf2, [
        {'text': '"Tirarei de voces o coracao de pedra..."', 'size': 18,
         'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - Ezequiel 36:26', 'size': 16, 'color': GOLD, 'italic': True}
    ], alignment=PP_ALIGN.LEFT, first=True, space_after=16)

    add_paragraph(tf2,
                  "Deus nao conserta, nao polui, nao educa o coracao de pedra. "
                  "Ele REMOVE.",
                  font_size=20, color=WHITE, bold=True, space_after=16)

    bullets = ["Orgulho", "Rebeldia", "Autossuficiencia",
               "Cegueira espiritual", "Resistencia a Deus"]
    for b in bullets:
        add_rich_paragraph(tf2, [
            {'text': '\u2022  ', 'size': 18, 'color': PURPLE},
            {'text': b, 'size': 18, 'color': WHITE}
        ], space_after=4)

    add_rich_paragraph(tf2, [
        {'text': '"Nao ha justo, nem um sequer."', 'size': 18,
         'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - Romanos 3:10', 'size': 16, 'color': GOLD, 'italic': True}
    ], space_before=16)

    # =========================================================================
    # SLIDE 4 - Coracao de Carne
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.3), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "Por Que Deus Da Um Coracao de Carne?",
                  font_size=36, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(1.5), Inches(11.733), Inches(5.5))
    tf2.word_wrap = True
    add_paragraph(tf2,
                  "O coracao de carne finalmente sente o que o coracao de pedra ignorava:",
                  font_size=20, color=WHITE, first=True, space_after=16)

    bullets = ["Tristeza pelo pecado", "Necessidade de Deus", "Fome espiritual",
               "Dependencia de Cristo", "Desejo de misericordia"]
    for b in bullets:
        add_rich_paragraph(tf2, [
            {'text': '\u2022  ', 'size': 18, 'color': PURPLE},
            {'text': b, 'size': 18, 'color': WHITE}
        ], space_after=4)

    add_rich_paragraph(tf2, [
        {'text': '"Se alguem esta em Cristo, nova criatura e."', 'size': 18,
         'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - 2 Corintios 5:17', 'size': 16, 'color': GOLD, 'italic': True}
    ], space_before=16)

    # =========================================================================
    # SLIDE 5 - Obra de Deus
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.3), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "2. O Novo Coracao E Obra de Deus",
                  font_size=36, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(1.5), Inches(1.6), Inches(10.333), Inches(2.5))
    tf2.word_wrap = True
    statements = [
        '"Eu darei um novo coracao."',
        '"Eu porei um novo espirito."',
        '"Eu tirarei o coracao de pedra."',
        '"Eu darei um coracao de carne."'
    ]
    for i, s in enumerate(statements):
        add_paragraph(tf2, s, font_size=22, color=PURPLE, bold=True,
                      alignment=PP_ALIGN.CENTER, first=(i == 0), space_after=8)

    tf3 = add_text_box(slide, Inches(0.8), Inches(4.3), Inches(11.733), Inches(2.5))
    tf3.word_wrap = True
    add_rich_paragraph(tf3, [
        {'text': '"Ele vos deu vida, estando vos mortos em delitos e pecados."',
         'size': 18, 'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - Efesios 2:1', 'size': 16, 'color': GOLD, 'italic': True}
    ], first=True, space_after=12)

    add_rich_paragraph(tf3, [
        {'text': '"Nao por obras de justica praticadas por nos, mas segundo Sua misericordia, '
                 'Ele nos salvou."',
         'size': 18, 'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - Tito 3:5', 'size': 16, 'color': GOLD, 'italic': True}
    ], space_after=8)

    # =========================================================================
    # SLIDE 6 - Revela Quem Somos
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.3), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "3. O Novo Coracao Revela Quem Realmente Somos",
                  font_size=34, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(1.5), Inches(11.733), Inches(5.5))
    tf2.word_wrap = True
    add_paragraph(tf2,
                  "O novo coracao nao nos torna perfeitos - nos torna honestos diante de Deus.",
                  font_size=20, color=WHITE, first=True, space_after=16)

    bullets = ["Orgulho", "Egoismo", "Incredulidade",
               "Hipocrisia", "Desejos errados", "Amargura"]
    for b in bullets:
        add_rich_paragraph(tf2, [
            {'text': '\u2022  ', 'size': 18, 'color': PURPLE},
            {'text': b, 'size': 18, 'color': WHITE}
        ], space_after=4)

    add_rich_paragraph(tf2, [
        {'text': '"Se confessarmos os nossos pecados, Ele e fiel e justo para nos perdoar."',
         'size': 18, 'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - 1 Joao 1:8-9', 'size': 16, 'color': GOLD, 'italic': True}
    ], space_before=16)

    # =========================================================================
    # SLIDE 7 - Ilustracao
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.5), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "Ilustracao: O Amigo Diabetico",
                  font_size=36, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(1.8), Inches(11.733), Inches(4.5))
    tf2.word_wrap = True
    add_paragraph(tf2,
                  "Um homem com diabetes que nao sabia que estava doente.",
                  font_size=20, color=WHITE, first=True, space_after=12)
    add_paragraph(tf2,
                  "A dor parecia ruim, mas na verdade era misericordia "
                  "revelando a doenca.",
                  font_size=20, color=WHITE, space_after=12)
    add_paragraph(tf2,
                  "Assim e a conviccao do Espirito Santo: parece dor, "
                  "mas e cura.",
                  font_size=20, color=WHITE, space_after=24)
    add_paragraph(tf2,
                  "Conviccao e prova de que Deus esta agindo dentro de voce.",
                  font_size=22, color=GOLD, bold=True, alignment=PP_ALIGN.CENTER,
                  space_before=12)

    # =========================================================================
    # SLIDE 8 - Pare de Confiar
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.3), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "4. Pare de Confiar no Velho Coracao",
                  font_size=36, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(1.6), Inches(11.733), Inches(5))
    tf2.word_wrap = True
    add_rich_paragraph(tf2, [
        {'text': 'A cultura diz: ', 'size': 20, 'color': WHITE},
        {'text': '"Siga seu coracao"', 'size': 20, 'color': PURPLE, 'bold': True}
    ], first=True, space_after=16)

    add_rich_paragraph(tf2, [
        {'text': 'A Biblia diz: ', 'size': 20, 'color': WHITE},
        {'text': '"Enganoso e o coracao, mais do que todas as coisas."',
         'size': 20, 'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - Jeremias 17:9', 'size': 16, 'color': GOLD, 'italic': True}
    ], space_after=24)

    add_paragraph(tf2,
                  "O velho coracao mente. Ele diz que voce nao precisa de Deus. "
                  "O novo coracao reconhece a verdade.",
                  font_size=20, color=WHITE, space_after=20)

    add_rich_paragraph(tf2, [
        {'text': '"Sem mim nada podeis fazer."', 'size': 20,
         'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - Joao 15:5', 'size': 16, 'color': GOLD, 'italic': True}
    ], space_before=8)

    # =========================================================================
    # SLIDE 9 - Leva Para Jesus
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.3), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "5. O Novo Coracao Nos Leva Para Jesus",
                  font_size=36, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(1.6), Inches(11.733), Inches(5))
    tf2.word_wrap = True
    add_paragraph(tf2,
                  "O velho coracao nos afasta de Cristo.",
                  font_size=20, color=WHITE, first=True, space_after=8)
    add_paragraph(tf2,
                  "O novo coracao nos faz correr para Cristo.",
                  font_size=20, color=WHITE, space_after=20)

    add_paragraph(tf2,
                  '"Olha o quanto eu preciso de Jesus."',
                  font_size=22, color=GOLD, bold=True, alignment=PP_ALIGN.CENTER,
                  space_after=20)

    add_rich_paragraph(tf2, [
        {'text': '"Acheguemo-nos, portanto, confiadamente ao trono da graca."',
         'size': 18, 'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - Hebreus 4:16', 'size': 16, 'color': GOLD, 'italic': True}
    ], space_before=8)

    # =========================================================================
    # SLIDE 10 - Aplicacao Pratica
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.3), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "Aplicacao Pratica",
                  font_size=36, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(1.5), Inches(11.733), Inches(5.5))
    tf2.word_wrap = True

    # Point 1
    add_rich_paragraph(tf2, [
        {'text': '1. ', 'size': 20, 'color': PURPLE, 'bold': True},
        {'text': 'Leve Tudo Para a Cruz', 'size': 20, 'color': WHITE, 'bold': True}
    ], first=True, space_after=4)
    add_paragraph(tf2, "    Todo pensamento, toda emocao, todo desejo.",
                  font_size=18, color=LIGHT_GRAY, space_after=16)

    # Point 2
    add_rich_paragraph(tf2, [
        {'text': '2. ', 'size': 20, 'color': PURPLE, 'bold': True},
        {'text': 'Pare de Medir Sua Vida Espiritual Pelos Sentimentos',
         'size': 20, 'color': WHITE, 'bold': True}
    ], space_after=4)
    add_paragraph(tf2, '    "Quao rapido eu volto para Jesus?"',
                  font_size=18, color=LIGHT_GRAY, space_after=16)

    # Point 3
    add_rich_paragraph(tf2, [
        {'text': '3. ', 'size': 20, 'color': PURPLE, 'bold': True},
        {'text': 'Lembre-se Que a Base E Misericordia',
         'size': 20, 'color': WHITE, 'bold': True}
    ], space_after=16)

    add_rich_paragraph(tf2, [
        {'text': '"Deus e quem efetua em vos tanto o querer como o realizar, '
                 'segundo a Sua boa vontade."',
         'size': 18, 'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - Filipenses 2:13', 'size': 16, 'color': GOLD, 'italic': True}
    ], space_before=8)

    # =========================================================================
    # SLIDE 11 - Conclusao
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.5), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "Conclusao",
                  font_size=40, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(2.0), Inches(11.733), Inches(4))
    tf2.word_wrap = True

    add_rich_paragraph(tf2, [
        {'text': 'Coracao de pedra: ', 'size': 22, 'color': PURPLE, 'bold': True},
        {'text': '"Eu consigo viver sem Deus."', 'size': 22, 'color': WHITE}
    ], first=True, space_after=20)

    add_rich_paragraph(tf2, [
        {'text': 'Coracao de carne: ', 'size': 22, 'color': PURPLE, 'bold': True},
        {'text': '"Eu preciso desesperadamente de Jesus."', 'size': 22, 'color': WHITE}
    ], space_after=30)

    add_paragraph(tf2,
                  "A verdadeira transformacao comeca na dependencia sincera de Cristo.",
                  font_size=22, color=GOLD, bold=True, alignment=PP_ALIGN.CENTER,
                  space_before=12)

    # =========================================================================
    # SLIDE 12 - Apelo Final
    # =========================================================================
    slide = prs.slides.add_slide(blank_layout)
    set_slide_background(slide, DARK_BG)

    tf = add_text_box(slide, Inches(0.8), Inches(0.3), Inches(11.733), Inches(1.2))
    tf.word_wrap = True
    add_paragraph(tf, "Apelo Final",
                  font_size=40, color=GOLD, bold=True, alignment=PP_ALIGN.LEFT,
                  first=True)

    tf2 = add_text_box(slide, Inches(0.8), Inches(1.5), Inches(11.733), Inches(5.5))
    tf2.word_wrap = True
    add_paragraph(tf2,
                  "Deus esta te chamando para se render, nao para se salvar.",
                  font_size=20, color=WHITE, first=True, space_after=10)
    add_paragraph(tf2,
                  "A salvacao nunca foi sobre suas obras - sempre sobre a misericordia dEle.",
                  font_size=20, color=WHITE, space_after=10)
    add_paragraph(tf2,
                  "A maior prova do novo coracao nao e perfeicao - e perceber que sem "
                  "Jesus Cristo, voce nao tem nada... e Ele e tudo.",
                  font_size=20, color=WHITE, space_after=20)

    add_rich_paragraph(tf2, [
        {'text': '"Vinde a mim todos os que estais cansados e sobrecarregados, '
                 'e eu vos aliviarei."',
         'size': 18, 'color': LIGHT_GRAY, 'italic': True},
        {'text': ' - Mateus 11:28', 'size': 16, 'color': GOLD, 'italic': True}
    ], space_before=8, space_after=24)

    add_paragraph(tf2, "Amem.",
                  font_size=28, color=GOLD, bold=True, alignment=PP_ALIGN.CENTER,
                  space_before=12)

    # Save presentation
    prs.save('/projects/sandbox/Okodebronz/O_Novo_Coracao.pptx')
    print("Presentation saved successfully: O_Novo_Coracao.pptx")
    print(f"Total slides: {len(prs.slides)}")


if __name__ == '__main__':
    create_presentation()
