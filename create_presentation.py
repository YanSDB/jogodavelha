#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para criar apresentação PowerPoint interativa sobre Gestão de Projetos
PBL, CBL e SBL
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def create_title_slide(prs):
    """Slide 1: Título"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Layout em branco

    # Fundo com cor
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)  # Azul escuro

    # Título principal
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "METODOLOGIAS ATIVAS DE APRENDIZAGEM"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(44)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER

    # Subtítulo
    subtitle_box = slide.shapes.add_textbox(Inches(0.5), Inches(3.8), Inches(9), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "PBL • CBL • SBL"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(36)
    subtitle_para.font.color.rgb = RGBColor(255, 200, 0)
    subtitle_para.alignment = PP_ALIGN.CENTER

    # Info
    info_box = slide.shapes.add_textbox(Inches(0.5), Inches(5.2), Inches(9), Inches(0.5))
    info_frame = info_box.text_frame
    info_frame.text = "Gestão de Projetos"
    info_para = info_frame.paragraphs[0]
    info_para.font.size = Pt(20)
    info_para.font.color.rgb = RGBColor(200, 200, 200)
    info_para.alignment = PP_ALIGN.CENTER


def create_intro_slide(prs):
    """Slide 2: Introdução"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fundo
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 245, 245)

    # Título
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "O QUE SÃO METODOLOGIAS ATIVAS?"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(0, 51, 102)
    title_para.alignment = PP_ALIGN.CENTER

    # Caixa de texto principal
    text_box = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8), Inches(3))
    text_frame = text_box.text_frame
    text_frame.word_wrap = True

    # Conteúdo
    p1 = text_frame.paragraphs[0]
    p1.text = "Abordagens pedagógicas centradas no estudante"
    p1.font.size = Pt(22)
    p1.font.color.rgb = RGBColor(51, 51, 51)
    p1.space_after = Pt(15)

    # Características
    for text in [
        "✓ Foco na aprendizagem ativa e experiencial",
        "✓ Desenvolvimento de competências práticas",
        "✓ Trabalho colaborativo e autonomia",
        "✓ Resolução de problemas reais"
    ]:
        p = text_frame.add_paragraph()
        p.text = text
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(0, 102, 153)
        p.space_before = Pt(10)
        p.level = 0

    # Caixa de destaque
    highlight_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1.5), Inches(5.2), Inches(7), Inches(0.8)
    )
    highlight_box.fill.solid()
    highlight_box.fill.fore_color.rgb = RGBColor(255, 200, 0)
    highlight_box.line.color.rgb = RGBColor(255, 150, 0)

    highlight_text = highlight_box.text_frame
    highlight_text.text = "O aluno é protagonista da sua aprendizagem"
    highlight_para = highlight_text.paragraphs[0]
    highlight_para.font.size = Pt(20)
    highlight_para.font.bold = True
    highlight_para.font.color.rgb = RGBColor(0, 51, 102)
    highlight_para.alignment = PP_ALIGN.CENTER
    highlight_text.vertical_anchor = MSO_ANCHOR.MIDDLE


def create_pbl_slide(prs):
    """Slide 3: PBL - Problem-Based Learning"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fundo
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(240, 248, 255)

    # Título com fundo colorido
    title_shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.5), Inches(0.3), Inches(9), Inches(0.9)
    )
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(0, 102, 204)
    title_shape.line.fill.background()

    title_frame = title_shape.text_frame
    title_frame.text = "PBL - Problem-Based Learning"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(32)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    title_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    # Definição
    def_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(0.8))
    def_frame = def_box.text_frame
    def_frame.text = "Aprendizagem baseada em problemas reais ou simulados"
    def_para = def_frame.paragraphs[0]
    def_para.font.size = Pt(20)
    def_para.font.italic = True
    def_para.font.color.rgb = RGBColor(51, 51, 51)
    def_para.alignment = PP_ALIGN.CENTER

    # Características principais - dividido em duas colunas
    # Coluna 1
    col1_box = slide.shapes.add_textbox(Inches(0.8), Inches(2.6), Inches(4.2), Inches(3))
    col1_frame = col1_box.text_frame
    col1_frame.word_wrap = True

    col1_title = col1_frame.paragraphs[0]
    col1_title.text = "CARACTERÍSTICAS:"
    col1_title.font.size = Pt(18)
    col1_title.font.bold = True
    col1_title.font.color.rgb = RGBColor(0, 102, 204)
    col1_title.space_after = Pt(10)

    for text in [
        "• Problema como ponto de partida",
        "• Grupos pequenos (6-8 alunos)",
        "• Tutor facilitador",
        "• Processo sistemático de 7 passos"
    ]:
        p = col1_frame.add_paragraph()
        p.text = text
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(51, 51, 51)
        p.space_before = Pt(8)

    # Coluna 2
    col2_box = slide.shapes.add_textbox(Inches(5.3), Inches(2.6), Inches(4.2), Inches(3))
    col2_frame = col2_box.text_frame
    col2_frame.word_wrap = True

    col2_title = col2_frame.paragraphs[0]
    col2_title.text = "BENEFÍCIOS:"
    col2_title.font.size = Pt(18)
    col2_title.font.bold = True
    col2_title.font.color.rgb = RGBColor(0, 102, 204)
    col2_title.space_after = Pt(10)

    for text in [
        "• Pensamento crítico",
        "• Trabalho colaborativo",
        "• Aprendizagem autodirigida",
        "• Integração teoria-prática"
    ]:
        p = col2_frame.add_paragraph()
        p.text = text
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(51, 51, 51)
        p.space_before = Pt(8)

    # Exemplo prático
    example_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1), Inches(5.8), Inches(8), Inches(1)
    )
    example_box.fill.solid()
    example_box.fill.fore_color.rgb = RGBColor(230, 240, 255)
    example_box.line.color.rgb = RGBColor(0, 102, 204)

    example_frame = example_box.text_frame
    example_frame.word_wrap = True
    ex_title = example_frame.paragraphs[0]
    ex_title.text = "💡 EXEMPLO: "
    ex_title.font.size = Pt(16)
    ex_title.font.bold = True
    ex_title.font.color.rgb = RGBColor(0, 102, 204)

    ex_text = example_frame.add_paragraph()
    ex_text.text = "Como melhorar a eficiência energética de um edifício universitário?"
    ex_text.font.size = Pt(15)
    ex_text.font.color.rgb = RGBColor(51, 51, 51)


def create_cbl_slide(prs):
    """Slide 4: CBL - Challenge-Based Learning"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fundo
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 250, 240)

    # Título com fundo colorido
    title_shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.5), Inches(0.3), Inches(9), Inches(0.9)
    )
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(255, 140, 0)
    title_shape.line.fill.background()

    title_frame = title_shape.text_frame
    title_frame.text = "CBL - Challenge-Based Learning"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(32)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    title_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    # Definição
    def_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(0.8))
    def_frame = def_box.text_frame
    def_frame.text = "Aprendizagem através de desafios abertos e complexos"
    def_para = def_frame.paragraphs[0]
    def_para.font.size = Pt(20)
    def_para.font.italic = True
    def_para.font.color.rgb = RGBColor(51, 51, 51)
    def_para.alignment = PP_ALIGN.CENTER

    # Framework CBL - 3 fases
    phases = [
        ("ENGAGE", "Identificação do desafio relevante", 1.2),
        ("INVESTIGATE", "Pesquisa e análise profunda", 3.9),
        ("ACT", "Solução e implementação", 6.6)
    ]

    for phase, desc, left_pos in phases:
        # Caixa da fase
        phase_box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(left_pos), Inches(2.6), Inches(2.3), Inches(1.3)
        )
        phase_box.fill.solid()
        phase_box.fill.fore_color.rgb = RGBColor(255, 140, 0)
        phase_box.line.color.rgb = RGBColor(204, 85, 0)
        phase_box.line.width = Pt(2)

        phase_frame = phase_box.text_frame
        phase_frame.word_wrap = True

        phase_title = phase_frame.paragraphs[0]
        phase_title.text = phase
        phase_title.font.size = Pt(20)
        phase_title.font.bold = True
        phase_title.font.color.rgb = RGBColor(255, 255, 255)
        phase_title.alignment = PP_ALIGN.CENTER

        phase_desc = phase_frame.add_paragraph()
        phase_desc.text = desc
        phase_desc.font.size = Pt(13)
        phase_desc.font.color.rgb = RGBColor(255, 255, 255)
        phase_desc.alignment = PP_ALIGN.CENTER
        phase_desc.space_before = Pt(5)

    # Características
    char_box = slide.shapes.add_textbox(Inches(1), Inches(4.2), Inches(8), Inches(1.2))
    char_frame = char_box.text_frame
    char_frame.word_wrap = True

    char_title = char_frame.paragraphs[0]
    char_title.text = "CARACTERÍSTICAS PRINCIPAIS:"
    char_title.font.size = Pt(18)
    char_title.font.bold = True
    char_title.font.color.rgb = RGBColor(255, 140, 0)

    char_text = char_frame.add_paragraph()
    char_text.text = "• Conexão com o mundo real  • Uso intensivo de tecnologia  • Colaboração multidisciplinar  • Publicação de soluções"
    char_text.font.size = Pt(15)
    char_text.font.color.rgb = RGBColor(51, 51, 51)
    char_text.space_before = Pt(8)

    # Exemplo prático
    example_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1), Inches(5.8), Inches(8), Inches(1)
    )
    example_box.fill.solid()
    example_box.fill.fore_color.rgb = RGBColor(255, 245, 230)
    example_box.line.color.rgb = RGBColor(255, 140, 0)

    example_frame = example_box.text_frame
    example_frame.word_wrap = True
    ex_title = example_frame.paragraphs[0]
    ex_title.text = "💡 EXEMPLO: "
    ex_title.font.size = Pt(16)
    ex_title.font.bold = True
    ex_title.font.color.rgb = RGBColor(255, 140, 0)

    ex_text = example_frame.add_paragraph()
    ex_text.text = "Como reduzir o desperdício de alimentos na comunidade local?"
    ex_text.font.size = Pt(15)
    ex_text.font.color.rgb = RGBColor(51, 51, 51)


def create_sbl_slide(prs):
    """Slide 5: SBL - Studio-Based Learning"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fundo
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(245, 255, 245)

    # Título com fundo colorido
    title_shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.5), Inches(0.3), Inches(9), Inches(0.9)
    )
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(34, 139, 34)
    title_shape.line.fill.background()

    title_frame = title_shape.text_frame
    title_frame.text = "SBL - Studio-Based Learning"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(32)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    title_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    # Definição
    def_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(0.8))
    def_frame = def_box.text_frame
    def_frame.text = "Aprendizagem através de projetos criativos em ambiente colaborativo"
    def_para = def_frame.paragraphs[0]
    def_para.font.size = Pt(20)
    def_para.font.italic = True
    def_para.font.color.rgb = RGBColor(51, 51, 51)
    def_para.alignment = PP_ALIGN.CENTER

    # Elementos-chave
    elements = [
        ("🎨", "CRIATIVIDADE", "Foco em design e inovação"),
        ("👥", "CRÍTICA", "Feedback contínuo e construtivo"),
        ("🔄", "ITERAÇÃO", "Desenvolvimento progressivo"),
        ("📊", "APRESENTAÇÃO", "Comunicação visual e oral")
    ]

    y_pos = 2.5
    for emoji, title, desc in elements:
        # Caixa do elemento
        element_box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(1.5), Inches(y_pos), Inches(7), Inches(0.7)
        )
        element_box.fill.solid()
        element_box.fill.fore_color.rgb = RGBColor(230, 255, 230)
        element_box.line.color.rgb = RGBColor(34, 139, 34)

        element_frame = element_box.text_frame
        element_para = element_frame.paragraphs[0]
        element_para.text = f"{emoji}  {title}:  {desc}"
        element_para.font.size = Pt(16)
        element_para.font.color.rgb = RGBColor(51, 51, 51)
        element_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

        y_pos += 0.85

    # Aplicações
    app_box = slide.shapes.add_textbox(Inches(1), Inches(5.9), Inches(8), Inches(0.6))
    app_frame = app_box.text_frame
    app_title = app_frame.paragraphs[0]
    app_title.text = "ÁREAS DE APLICAÇÃO:"
    app_title.font.size = Pt(16)
    app_title.font.bold = True
    app_title.font.color.rgb = RGBColor(34, 139, 34)

    app_text = app_frame.add_paragraph()
    app_text.text = "Arquitetura • Design • Engenharia • Artes • Comunicação"
    app_text.font.size = Pt(14)
    app_text.font.color.rgb = RGBColor(51, 51, 51)
    app_text.alignment = PP_ALIGN.CENTER


def create_comparison_slide(prs):
    """Slide 6: Comparação entre metodologias"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fundo
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(250, 250, 250)

    # Título
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "COMPARAÇÃO DAS METODOLOGIAS"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(32)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(51, 51, 51)
    title_para.alignment = PP_ALIGN.CENTER

    # Tabela comparativa
    rows = 5
    cols = 4
    left = Inches(0.7)
    top = Inches(1.3)
    width = Inches(8.6)
    height = Inches(4.5)

    table = slide.shapes.add_table(rows, cols, left, top, width, height).table

    # Cabeçalhos
    headers = ["ASPECTO", "PBL", "CBL", "SBL"]
    colors = [RGBColor(100, 100, 100), RGBColor(0, 102, 204),
              RGBColor(255, 140, 0), RGBColor(34, 139, 34)]

    for col_idx, (header, color) in enumerate(zip(headers, colors)):
        cell = table.cell(0, col_idx)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = color
        text_frame = cell.text_frame
        text_frame.paragraphs[0].font.size = Pt(14)
        text_frame.paragraphs[0].font.bold = True
        text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)
        text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER

    # Dados da tabela
    data = [
        ["Foco Principal", "Problema específico", "Desafio aberto", "Projeto criativo"],
        ["Estrutura", "7 passos definidos", "3 fases flexíveis", "Iterações livres"],
        ["Papel do Professor", "Tutor facilitador", "Coach orientador", "Crítico mentor"],
        ["Resultado", "Solução de problema", "Impacto real", "Produto/Protótipo"]
    ]

    for row_idx, row_data in enumerate(data, start=1):
        for col_idx, cell_text in enumerate(row_data):
            cell = table.cell(row_idx, col_idx)
            cell.text = cell_text
            text_frame = cell.text_frame
            text_frame.paragraphs[0].font.size = Pt(12)
            text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

            # Cor de fundo alternada
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(245, 245, 245)

    # Nota de rodapé
    note_box = slide.shapes.add_textbox(Inches(1), Inches(6.2), Inches(8), Inches(0.5))
    note_frame = note_box.text_frame
    note_frame.text = "✓ Todas as metodologias promovem aprendizagem ativa e centrada no aluno"
    note_para = note_frame.paragraphs[0]
    note_para.font.size = Pt(14)
    note_para.font.italic = True
    note_para.font.color.rgb = RGBColor(100, 100, 100)
    note_para.alignment = PP_ALIGN.CENTER


def create_application_slide(prs):
    """Slide 7: Aplicação em Gestão de Projetos"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fundo com gradiente simulado
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(240, 248, 255)

    # Título
    title_shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.5), Inches(0.3), Inches(9), Inches(0.8)
    )
    title_shape.fill.solid()
    title_shape.fill.fore_color.rgb = RGBColor(70, 130, 180)
    title_shape.line.fill.background()

    title_frame = title_shape.text_frame
    title_frame.text = "APLICAÇÃO EM GESTÃO DE PROJETOS"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(30)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)
    title_para.alignment = PP_ALIGN.CENTER
    title_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    # Benefícios
    benefits_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(1.5))
    benefits_frame = benefits_box.text_frame
    benefits_frame.word_wrap = True

    ben_title = benefits_frame.paragraphs[0]
    ben_title.text = "COMPETÊNCIAS DESENVOLVIDAS:"
    ben_title.font.size = Pt(20)
    ben_title.font.bold = True
    ben_title.font.color.rgb = RGBColor(70, 130, 180)
    ben_title.space_after = Pt(10)

    competencies = [
        "Gestão de tempo e recursos",
        "Trabalho em equipe multidisciplinar",
        "Tomada de decisão sob incerteza",
        "Comunicação eficaz com stakeholders"
    ]

    for comp in competencies:
        p = benefits_frame.add_paragraph()
        p.text = f"→ {comp}"
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(51, 51, 51)
        p.space_before = Pt(8)

    # Integração com metodologias ágeis
    agile_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1), Inches(3.4), Inches(8), Inches(1.2)
    )
    agile_box.fill.solid()
    agile_box.fill.fore_color.rgb = RGBColor(255, 250, 205)
    agile_box.line.color.rgb = RGBColor(255, 215, 0)
    agile_box.line.width = Pt(2)

    agile_frame = agile_box.text_frame
    agile_frame.word_wrap = True

    agile_title = agile_frame.paragraphs[0]
    agile_title.text = "🔄 INTEGRAÇÃO COM METODOLOGIAS ÁGEIS"
    agile_title.font.size = Pt(18)
    agile_title.font.bold = True
    agile_title.font.color.rgb = RGBColor(184, 134, 11)
    agile_title.alignment = PP_ALIGN.CENTER

    agile_text = agile_frame.add_paragraph()
    agile_text.text = "Sprints • Retrospectivas • Entregas incrementais • Feedback contínuo"
    agile_text.font.size = Pt(15)
    agile_text.font.color.rgb = RGBColor(51, 51, 51)
    agile_text.alignment = PP_ALIGN.CENTER
    agile_text.space_before = Pt(8)

    # Casos práticos - 3 caixas
    cases = [
        ("PBL", "Análise de falhas em projetos reais", RGBColor(0, 102, 204)),
        ("CBL", "Melhoria de processos organizacionais", RGBColor(255, 140, 0)),
        ("SBL", "Desenvolvimento de ferramentas de gestão", RGBColor(34, 139, 34))
    ]

    x_positions = [1, 4, 7]
    for (method, case, color), x_pos in zip(cases, x_positions):
        case_box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x_pos), Inches(4.9), Inches(2.5), Inches(1.3)
        )
        case_box.fill.solid()
        case_box.fill.fore_color.rgb = color
        case_box.line.color.rgb = color

        case_frame = case_box.text_frame
        case_frame.word_wrap = True

        case_title = case_frame.paragraphs[0]
        case_title.text = method
        case_title.font.size = Pt(16)
        case_title.font.bold = True
        case_title.font.color.rgb = RGBColor(255, 255, 255)
        case_title.alignment = PP_ALIGN.CENTER

        case_text = case_frame.add_paragraph()
        case_text.text = case
        case_text.font.size = Pt(12)
        case_text.font.color.rgb = RGBColor(255, 255, 255)
        case_text.alignment = PP_ALIGN.CENTER
        case_text.space_before = Pt(8)


def create_conclusion_slide(prs):
    """Slide 8: Conclusões"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fundo
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)

    # Título
    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(1))
    title_frame = title_box.text_frame
    title_frame.text = "CONCLUSÕES"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(40)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 200, 0)
    title_para.alignment = PP_ALIGN.CENTER

    # Pontos-chave
    points_box = slide.shapes.add_textbox(Inches(1.5), Inches(2), Inches(7), Inches(3.5))
    points_frame = points_box.text_frame
    points_frame.word_wrap = True

    key_points = [
        "Metodologias ativas transformam o papel do estudante",
        "PBL, CBL e SBL são complementares, não excludentes",
        "Aplicação eficaz requer adaptação ao contexto",
        "Essenciais para formar gestores de projetos preparados",
        "Desenvolvem competências do século XXI"
    ]

    for i, point in enumerate(key_points):
        if i == 0:
            p = points_frame.paragraphs[0]
        else:
            p = points_frame.add_paragraph()

        p.text = f"✓ {point}"
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.space_before = Pt(15)

    # Mensagem final
    final_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1.5), Inches(5.8), Inches(7), Inches(0.8)
    )
    final_box.fill.solid()
    final_box.fill.fore_color.rgb = RGBColor(255, 200, 0)
    final_box.line.fill.background()

    final_frame = final_box.text_frame
    final_frame.text = "O futuro da educação é ativo, colaborativo e centrado no aluno"
    final_para = final_frame.paragraphs[0]
    final_para.font.size = Pt(18)
    final_para.font.bold = True
    final_para.font.color.rgb = RGBColor(0, 51, 102)
    final_para.alignment = PP_ALIGN.CENTER
    final_frame.vertical_anchor = MSO_ANCHOR.MIDDLE


def create_thanks_slide(prs):
    """Slide 9: Agradecimentos"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Fundo
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)

    # Mensagem principal
    thanks_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(2))
    thanks_frame = thanks_box.text_frame

    thanks_main = thanks_frame.paragraphs[0]
    thanks_main.text = "OBRIGADO!"
    thanks_main.font.size = Pt(60)
    thanks_main.font.bold = True
    thanks_main.font.color.rgb = RGBColor(255, 200, 0)
    thanks_main.alignment = PP_ALIGN.CENTER

    thanks_sub = thanks_frame.add_paragraph()
    thanks_sub.text = "Perguntas?"
    thanks_sub.font.size = Pt(36)
    thanks_sub.font.color.rgb = RGBColor(255, 255, 255)
    thanks_sub.alignment = PP_ALIGN.CENTER
    thanks_sub.space_before = Pt(20)

    # Info
    info_box = slide.shapes.add_textbox(Inches(1), Inches(5.5), Inches(8), Inches(0.8))
    info_frame = info_box.text_frame
    info_frame.text = "Gestão de Projetos • Metodologias Ativas"
    info_para = info_frame.paragraphs[0]
    info_para.font.size = Pt(18)
    info_para.font.color.rgb = RGBColor(200, 200, 200)
    info_para.alignment = PP_ALIGN.CENTER


def main():
    """Função principal para criar a apresentação"""
    print("🎨 Criando apresentação PowerPoint interativa...")

    # Criar apresentação
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # Criar slides
    print("📄 Criando slide 1: Título...")
    create_title_slide(prs)

    print("📄 Criando slide 2: Introdução...")
    create_intro_slide(prs)

    print("📄 Criando slide 3: PBL...")
    create_pbl_slide(prs)

    print("📄 Criando slide 4: CBL...")
    create_cbl_slide(prs)

    print("📄 Criando slide 5: SBL...")
    create_sbl_slide(prs)

    print("📄 Criando slide 6: Comparação...")
    create_comparison_slide(prs)

    print("📄 Criando slide 7: Aplicação...")
    create_application_slide(prs)

    print("📄 Criando slide 8: Conclusões...")
    create_conclusion_slide(prs)

    print("📄 Criando slide 9: Agradecimentos...")
    create_thanks_slide(prs)

    # Salvar apresentação
    output_file = '/vercel/sandbox/Apresentacao_Gestao_Projetos_PBL_CBL_SBL.pptx'
    prs.save(output_file)

    print(f"\n✅ Apresentação criada com sucesso!")
    print(f"📁 Arquivo: {output_file}")
    print(f"📊 Total de slides: {len(prs.slides)}")
    print(f"⏱️  Tempo estimado de apresentação: 8-10 minutos")
    print("\n💡 DICAS PARA APRESENTAÇÃO:")
    print("   • Pratique a transição entre slides")
    print("   • Use exemplos do seu contexto")
    print("   • Interaja com a audiência nos slides de comparação")
    print("   • Reserve 2-3 min para perguntas")


if __name__ == "__main__":
    main()
