#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para criar apresentação PowerPoint interativa
Trabalho de Gestão de Projetos - PBL, CBL e SBL
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE

def add_title_slide(prs):
    """Slide 1: Título"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout

    # Background color
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0, 51, 102)  # Azul escuro

    # Logo/Title box
    title_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(1), Inches(1.5), Inches(8), Inches(1.5)
    )
    title_box.fill.solid()
    title_box.fill.fore_color.rgb = RGBColor(255, 255, 255)
    title_box.line.color.rgb = RGBColor(255, 102, 0)  # Laranja
    title_box.line.width = Pt(3)

    tf = title_box.text_frame
    tf.text = "Gestão de Projetos"
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)

    # Subtitle
    subtitle_box = slide.shapes.add_textbox(
        Inches(1), Inches(3.2), Inches(8), Inches(1)
    )
    tf = subtitle_box.text_frame
    tf.text = "PBL • CBL • SBL"
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(32)
    p.font.color.rgb = RGBColor(255, 255, 255)

    # University info
    info_box = slide.shapes.add_textbox(
        Inches(1), Inches(5.5), Inches(8), Inches(1)
    )
    tf = info_box.text_frame
    tf.text = "Universidade Europeia\n2025"
    for paragraph in tf.paragraphs:
        paragraph.alignment = PP_ALIGN.CENTER
        paragraph.font.size = Pt(18)
        paragraph.font.color.rgb = RGBColor(255, 255, 255)

def add_section_header(slide, title_text, slide_number):
    """Adiciona cabeçalho de seção a um slide"""
    # Header bar
    header = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0), Inches(0), Inches(10), Inches(0.8)
    )
    header.fill.solid()
    header.fill.fore_color.rgb = RGBColor(0, 51, 102)
    header.line.fill.background()

    # Title text
    tf = header.text_frame
    tf.text = title_text
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    # Slide number
    slide_num = slide.shapes.add_textbox(
        Inches(9), Inches(7), Inches(0.8), Inches(0.3)
    )
    tf = slide_num.text_frame
    tf.text = str(slide_number)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    p.font.size = Pt(12)
    p.font.color.rgb = RGBColor(128, 128, 128)

def add_sumario_executivo(prs, slide_num):
    """Slide 2: Sumário Executivo"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Sumário Executivo", slide_num)

    # Content box
    content = slide.shapes.add_textbox(
        Inches(0.5), Inches(1.2), Inches(9), Inches(5.5)
    )
    tf = content.text_frame
    tf.word_wrap = True

    # Problem statement box
    p = tf.paragraphs[0]
    p.text = "🎯 Contexto do Projeto"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 102, 0)
    p.space_after = Pt(12)

    problem = tf.add_paragraph()
    problem.text = "Aplicação prática de metodologias de aprendizagem baseada em projetos ao mundo real"
    problem.font.size = Pt(16)
    problem.space_after = Pt(20)

    # Solution box
    solution_title = tf.add_paragraph()
    solution_title.text = "💡 Metodologias Aplicadas"
    solution_title.font.size = Pt(24)
    solution_title.font.bold = True
    solution_title.font.color.rgb = RGBColor(255, 102, 0)
    solution_title.space_after = Pt(12)

    methods = [
        "PBL (Project-Based Learning) - Aprendizagem baseada em projetos",
        "CBL (Challenge-Based Learning) - Aprendizagem baseada em desafios",
        "SBL (Scenario-Based Learning) - Aprendizagem baseada em cenários"
    ]

    for method in methods:
        p = tf.add_paragraph()
        p.text = f"• {method}"
        p.font.size = Pt(14)
        p.level = 0
        p.space_after = Pt(8)

def add_scope(prs, slide_num):
    """Slide 3: Scope e Out-of-Scope"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Scope e Out-of-Scope", slide_num)

    # Scope box (left side)
    scope_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.5), Inches(1.5), Inches(4.2), Inches(5)
    )
    scope_box.fill.solid()
    scope_box.fill.fore_color.rgb = RGBColor(220, 240, 220)
    scope_box.line.color.rgb = RGBColor(0, 128, 0)
    scope_box.line.width = Pt(2)

    tf = scope_box.text_frame
    tf.word_wrap = True

    p = tf.paragraphs[0]
    p.text = "✅ IN SCOPE"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 100, 0)
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(16)

    in_scope_items = [
        "Desenvolvimento de todas as peças técnicas",
        "Criação de matrizes de gestão",
        "Planeamento detalhado",
        "Timeline e marcos do projeto",
        "Identificação de stakeholders",
        "Apresentação final (10 min)"
    ]

    for item in in_scope_items:
        p = tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(13)
        p.space_after = Pt(6)

    # Out-of-Scope box (right side)
    out_scope_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(5.3), Inches(1.5), Inches(4.2), Inches(5)
    )
    out_scope_box.fill.solid()
    out_scope_box.fill.fore_color.rgb = RGBColor(255, 220, 220)
    out_scope_box.line.color.rgb = RGBColor(200, 0, 0)
    out_scope_box.line.width = Pt(2)

    tf = out_scope_box.text_frame
    tf.word_wrap = True

    p = tf.paragraphs[0]
    p.text = "❌ OUT OF SCOPE"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = RGBColor(150, 0, 0)
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(16)

    out_scope_items = [
        "Implementação técnica do projeto",
        "Desenvolvimento de software",
        "Testes de sistema",
        "Deploy em produção",
        "Manutenção pós-lançamento"
    ]

    for item in out_scope_items:
        p = tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(13)
        p.space_after = Pt(6)

def add_objetivos(prs, slide_num):
    """Slide 4: Objetivos"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Objetivos do Projeto", slide_num)

    # Global objectives
    global_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.5), Inches(1.3), Inches(9), Inches(2)
    )
    global_box.fill.solid()
    global_box.fill.fore_color.rgb = RGBColor(240, 248, 255)
    global_box.line.color.rgb = RGBColor(0, 51, 102)
    global_box.line.width = Pt(2)

    tf = global_box.text_frame
    tf.word_wrap = True

    p = tf.paragraphs[0]
    p.text = "🎯 Objetivo Global"
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)
    p.space_after = Pt(12)

    p = tf.add_paragraph()
    p.text = "Compreender e aplicar o processo completo de gestão de projetos a um cenário real, desenvolvendo competências práticas de planeamento, execução e apresentação."
    p.font.size = Pt(14)
    p.space_after = Pt(6)

    # Specific objectives
    specific_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.5), Inches(3.6), Inches(9), Inches(3.2)
    )
    specific_box.fill.solid()
    specific_box.fill.fore_color.rgb = RGBColor(255, 250, 240)
    specific_box.line.color.rgb = RGBColor(255, 102, 0)
    specific_box.line.width = Pt(2)

    tf = specific_box.text_frame
    tf.word_wrap = True

    p = tf.paragraphs[0]
    p.text = "🎯 Objetivos Específicos"
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 102, 0)
    p.space_after = Pt(12)

    specific_items = [
        "Definir claramente o scope e limites do projeto",
        "Desenvolver timeline realista com marcos de controlo",
        "Identificar e mapear todos os stakeholders",
        "Criar matrizes de recursos e responsabilidades (RACI)",
        "Elaborar planeamento detalhado com precedências",
        "Apresentar resultados de forma clara e profissional"
    ]

    for item in specific_items:
        p = tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(13)
        p.space_after = Pt(6)

def add_timeline(prs, slide_num):
    """Slide 5: Timeline"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Timeline do Projeto", slide_num)

    # Timeline visual
    phases = [
        {"name": "Fase 1: Iniciação", "weeks": "Semanas 1-2", "color": RGBColor(100, 149, 237)},
        {"name": "Fase 2: Planeamento", "weeks": "Semanas 3-4", "color": RGBColor(147, 112, 219)},
        {"name": "Fase 3: Execução", "weeks": "Semanas 5-8", "color": RGBColor(255, 165, 0)},
        {"name": "Fase 4: Monitorização", "weeks": "Semanas 9-10", "color": RGBColor(50, 205, 50)},
        {"name": "Fase 5: Encerramento", "weeks": "Semanas 11-12", "color": RGBColor(220, 20, 60)}
    ]

    y_start = 1.5
    box_height = 0.9
    box_width = 8.5

    for i, phase in enumerate(phases):
        y_pos = y_start + (i * 1.1)

        # Phase box
        phase_box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(0.7), Inches(y_pos), Inches(box_width), Inches(box_height)
        )
        phase_box.fill.solid()
        phase_box.fill.fore_color.rgb = phase["color"]
        phase_box.line.color.rgb = RGBColor(255, 255, 255)
        phase_box.line.width = Pt(2)

        tf = phase_box.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

        p = tf.paragraphs[0]
        p.text = f"{phase['name']}\n{phase['weeks']}"
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER

    # Key milestones note
    note_box = slide.shapes.add_textbox(
        Inches(0.7), Inches(7), Inches(8.5), Inches(0.5)
    )
    tf = note_box.text_frame
    p = tf.paragraphs[0]
    p.text = "⚠️ Pontos de Controlo: Revisões ao final de cada fase • Entregas parciais nas semanas 4 e 8"
    p.font.size = Pt(12)
    p.font.italic = True
    p.font.color.rgb = RGBColor(100, 100, 100)

def add_stakeholders(prs, slide_num):
    """Slide 6: Matriz de Stakeholders"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Matriz de Stakeholders", slide_num)

    # Create quadrant diagram
    # High Impact / High Interest
    high_high = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.5), Inches(1.3), Inches(4.5), Inches(2.8)
    )
    high_high.fill.solid()
    high_high.fill.fore_color.rgb = RGBColor(255, 200, 200)
    high_high.line.color.rgb = RGBColor(0, 0, 0)

    tf = high_high.text_frame
    p = tf.paragraphs[0]
    p.text = "GERIR DE PERTO\n(Alto Impacto/Alto Interesse)"
    p.font.size = Pt(14)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(10)

    p = tf.add_paragraph()
    p.text = "• Professor/Orientador\n• Equipa do Projeto\n• Avaliadores"
    p.font.size = Pt(12)
    p.alignment = PP_ALIGN.LEFT

    # High Impact / Low Interest
    high_low = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(5.0), Inches(1.3), Inches(4.5), Inches(2.8)
    )
    high_low.fill.solid()
    high_low.fill.fore_color.rgb = RGBColor(255, 255, 200)
    high_low.line.color.rgb = RGBColor(0, 0, 0)

    tf = high_low.text_frame
    p = tf.paragraphs[0]
    p.text = "MANTER SATISFEITO\n(Alto Impacto/Baixo Interesse)"
    p.font.size = Pt(14)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(10)

    p = tf.add_paragraph()
    p.text = "• Direção do Curso\n• Universidade\n• Patrocinadores"
    p.font.size = Pt(12)
    p.alignment = PP_ALIGN.LEFT

    # Low Impact / High Interest
    low_high = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(0.5), Inches(4.1), Inches(4.5), Inches(2.8)
    )
    low_high.fill.solid()
    low_high.fill.fore_color.rgb = RGBColor(200, 255, 200)
    low_high.line.color.rgb = RGBColor(0, 0, 0)

    tf = low_high.text_frame
    p = tf.paragraphs[0]
    p.text = "MANTER INFORMADO\n(Baixo Impacto/Alto Interesse)"
    p.font.size = Pt(14)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(10)

    p = tf.add_paragraph()
    p.text = "• Colegas de turma\n• Mentores\n• Consultores"
    p.font.size = Pt(12)
    p.alignment = PP_ALIGN.LEFT

    # Low Impact / Low Interest
    low_low = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(5.0), Inches(4.1), Inches(4.5), Inches(2.8)
    )
    low_low.fill.solid()
    low_low.fill.fore_color.rgb = RGBColor(220, 220, 220)
    low_low.line.color.rgb = RGBColor(0, 0, 0)

    tf = low_low.text_frame
    p = tf.paragraphs[0]
    p.text = "MONITORIZAR\n(Baixo Impacto/Baixo Interesse)"
    p.font.size = Pt(14)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(10)

    p = tf.add_paragraph()
    p.text = "• Comunidade externa\n• Observadores\n• Público geral"
    p.font.size = Pt(12)
    p.alignment = PP_ALIGN.LEFT

    # Axis labels
    interest_label = slide.shapes.add_textbox(
        Inches(0.2), Inches(3.5), Inches(0.3), Inches(2)
    )
    tf = interest_label.text_frame
    p = tf.paragraphs[0]
    p.text = "I\nN\nT\nE\nR\nE\nS\nS\nE"
    p.font.size = Pt(11)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER

    impact_label = slide.shapes.add_textbox(
        Inches(3.5), Inches(7), Inches(3), Inches(0.3)
    )
    tf = impact_label.text_frame
    p = tf.paragraphs[0]
    p.text = "IMPACTO"
    p.font.size = Pt(11)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER

def add_recursos(prs, slide_num):
    """Slide 7: Matriz de Recursos/Responsabilidades"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Recursos e Responsabilidades", slide_num)

    # Table header
    table_data = [
        ["Recurso", "Função no Projeto", "Responsabilidades", "Disponibilidade"],
        ["Gestor de Projeto", "Coordenação geral", "Planeamento, controlo, comunicação", "100%"],
        ["Analista", "Análise de dados", "Recolha, análise, relatórios", "75%"],
        ["Designer", "Design e apresentação", "Criação visual, templates", "50%"],
        ["Investigador", "Pesquisa", "Levantamento de informação", "60%"],
        ["Revisor", "Qualidade", "Revisão de documentos", "40%"]
    ]

    # Create table shape
    rows, cols = len(table_data), len(table_data[0])
    left = Inches(0.5)
    top = Inches(1.5)
    width = Inches(9)
    height = Inches(5)

    table = slide.shapes.add_table(rows, cols, left, top, width, height).table

    # Set column widths
    table.columns[0].width = Inches(2)
    table.columns[1].width = Inches(2)
    table.columns[2].width = Inches(3.5)
    table.columns[3].width = Inches(1.5)

    # Fill table
    for i, row_data in enumerate(table_data):
        for j, cell_data in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = cell_data

            # Format cell
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.size = Pt(11) if i > 0 else Pt(12)
                    run.font.bold = (i == 0)
                    run.font.color.rgb = RGBColor(255, 255, 255) if i == 0 else RGBColor(0, 0, 0)

            # Header row color
            if i == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(0, 51, 102)
            elif i % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(240, 240, 240)

def add_raci(prs, slide_num):
    """Slide 8: Matriz RACI"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Matriz RACI", slide_num)

    # RACI legend
    legend_box = slide.shapes.add_textbox(
        Inches(0.5), Inches(1.2), Inches(9), Inches(0.7)
    )
    tf = legend_box.text_frame
    p = tf.paragraphs[0]
    p.text = "R = Responsável | A = Aprovador | C = Consultado | I = Informado"
    p.font.size = Pt(12)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER
    p.font.color.rgb = RGBColor(0, 51, 102)

    # RACI table
    table_data = [
        ["Atividade", "Gestor", "Analista", "Designer", "Investigador", "Professor"],
        ["Definir Scope", "R", "C", "I", "C", "A"],
        ["Criar Timeline", "R", "C", "I", "I", "A"],
        ["Identificar Stakeholders", "R", "C", "I", "C", "A"],
        ["Desenvolver Matrizes", "A", "R", "C", "C", "I"],
        ["Recolher Dados", "I", "R", "I", "R", "C"],
        ["Criar Apresentação", "C", "C", "R", "C", "A"],
        ["Apresentação Final", "R", "R", "R", "R", "A"]
    ]

    rows, cols = len(table_data), len(table_data[0])
    left = Inches(0.5)
    top = Inches(2.1)
    width = Inches(9)
    height = Inches(4.5)

    table = slide.shapes.add_table(rows, cols, left, top, width, height).table

    # Set column widths
    table.columns[0].width = Inches(3)
    for i in range(1, cols):
        table.columns[i].width = Inches(1.2)

    # Fill and format table
    for i, row_data in enumerate(table_data):
        for j, cell_data in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = cell_data

            # Format cell
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.CENTER if j > 0 else PP_ALIGN.LEFT
                for run in paragraph.runs:
                    run.font.size = Pt(11) if i > 0 else Pt(12)
                    run.font.bold = (i == 0 or j == 0)
                    run.font.color.rgb = RGBColor(255, 255, 255) if i == 0 else RGBColor(0, 0, 0)

            # Header row/column color
            if i == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(0, 51, 102)
            elif j > 0:
                # Color code RACI cells
                if cell_data == "R":
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(255, 200, 200)
                elif cell_data == "A":
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(200, 255, 200)
                elif cell_data == "C":
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(255, 255, 200)
                elif cell_data == "I":
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = RGBColor(220, 220, 255)

def add_planeamento(prs, slide_num):
    """Slide 9: Planeamento"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Planeamento Detalhado", slide_num)

    # Planning table
    table_data = [
        ["Ação", "Responsável", "Início", "Fim", "Precedência"],
        ["Kickoff Meeting", "Gestor", "Sem 1", "Sem 1", "-"],
        ["Definição Scope", "Equipa", "Sem 1", "Sem 2", "1"],
        ["Criação Matrizes", "Analista", "Sem 2", "Sem 4", "2"],
        ["Recolha Dados", "Investigador", "Sem 3", "Sem 6", "2"],
        ["Análise Dados", "Analista", "Sem 6", "Sem 8", "4"],
        ["Desenvolvimento", "Equipa", "Sem 5", "Sem 9", "3,4"],
        ["Criação Apresentação", "Designer", "Sem 9", "Sem 11", "5,6"],
        ["Revisão Final", "Gestor", "Sem 11", "Sem 12", "7"],
        ["Apresentação", "Todos", "Sem 12", "Sem 12", "8"]
    ]

    rows, cols = len(table_data), len(table_data[0])
    left = Inches(0.5)
    top = Inches(1.5)
    width = Inches(9)
    height = Inches(5.5)

    table = slide.shapes.add_table(rows, cols, left, top, width, height).table

    # Set column widths
    table.columns[0].width = Inches(3)
    table.columns[1].width = Inches(2)
    table.columns[2].width = Inches(1.3)
    table.columns[3].width = Inches(1.3)
    table.columns[4].width = Inches(1.4)

    # Fill table
    for i, row_data in enumerate(table_data):
        for j, cell_data in enumerate(row_data):
            cell = table.cell(i, j)
            cell.text = cell_data

            # Format cell
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.CENTER if j > 0 else PP_ALIGN.LEFT
                for run in paragraph.runs:
                    run.font.size = Pt(10) if i > 0 else Pt(11)
                    run.font.bold = (i == 0)
                    run.font.color.rgb = RGBColor(255, 255, 255) if i == 0 else RGBColor(0, 0, 0)

            # Header row color
            if i == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(0, 51, 102)
            elif i % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(240, 248, 255)

def add_conclusoes(prs, slide_num):
    """Slide 10: Conclusões"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Conclusões e Próximos Passos", slide_num)

    # Key takeaways
    takeaways_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.5), Inches(1.5), Inches(9), Inches(2.5)
    )
    takeaways_box.fill.solid()
    takeaways_box.fill.fore_color.rgb = RGBColor(240, 248, 255)
    takeaways_box.line.color.rgb = RGBColor(0, 51, 102)
    takeaways_box.line.width = Pt(2)

    tf = takeaways_box.text_frame
    tf.word_wrap = True

    p = tf.paragraphs[0]
    p.text = "💡 Principais Aprendizagens"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)
    p.space_after = Pt(12)

    takeaways = [
        "Importância do planeamento estruturado na gestão de projetos",
        "Valor das metodologias PBL, CBL e SBL na aprendizagem prática",
        "Necessidade de comunicação clara com stakeholders",
        "Crítica da definição de responsabilidades (RACI) para o sucesso"
    ]

    for item in takeaways:
        p = tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(13)
        p.space_after = Pt(8)

    # Next steps
    next_box = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.5), Inches(4.2), Inches(9), Inches(2.5)
    )
    next_box.fill.solid()
    next_box.fill.fore_color.rgb = RGBColor(255, 250, 240)
    next_box.line.color.rgb = RGBColor(255, 102, 0)
    next_box.line.width = Pt(2)

    tf = next_box.text_frame
    tf.word_wrap = True

    p = tf.paragraphs[0]
    p.text = "🚀 Próximos Passos"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 102, 0)
    p.space_after = Pt(12)

    next_steps = [
        "Implementar as metodologias aprendidas em projetos reais",
        "Refinar continuamente os processos de gestão",
        "Aplicar feedback recebido para melhorias futuras",
        "Desenvolver competências de liderança e comunicação"
    ]

    for item in next_steps:
        p = tf.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(13)
        p.space_after = Pt(8)

def add_bibliografia(prs, slide_num):
    """Slide 11: Bibliografia"""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide, "Bibliografia e Referências", slide_num)

    content = slide.shapes.add_textbox(
        Inches(0.5), Inches(1.5), Inches(9), Inches(5.5)
    )
    tf = content.text_frame
    tf.word_wrap = True

    p = tf.paragraphs[0]
    p.text = "📚 Referências Bibliográficas"
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)
    p.space_after = Pt(16)

    references = [
        "Project Management Institute (PMI). (2021). A Guide to the Project Management Body of Knowledge (PMBOK Guide) - 7th Edition.",

        "Larmer, J., Mergendoller, J., & Boss, S. (2015). Setting the Standard for Project Based Learning. Buck Institute for Education.",

        "Johnson, L. F., Smith, R. S., Smythe, J. T., & Varon, R. K. (2009). Challenge-Based Learning: An Approach for Our Time. The New Media Consortium.",

        "Errington, E. (2010). Preparing Graduates for the Professions Using Scenario-Based Learning. University of Adelaide Press.",

        "Material fornecido pelo docente da UC de Gestão de Projetos - Universidade Europeia (2025)."
    ]

    for ref in references:
        p = tf.add_paragraph()
        p.text = ref
        p.font.size = Pt(11)
        p.space_after = Pt(12)
        p.line_spacing = 1.15

    # Thank you note
    thanks_box = slide.shapes.add_textbox(
        Inches(2), Inches(6.5), Inches(6), Inches(0.8)
    )
    tf = thanks_box.text_frame
    p = tf.paragraphs[0]
    p.text = "Obrigado pela atenção!\nPerguntas?"
    p.font.size = Pt(20)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)
    p.alignment = PP_ALIGN.CENTER

def main():
    """Função principal para criar a apresentação"""
    print("🎨 Criando apresentação PowerPoint interativa...")

    # Create presentation
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # Add all slides
    print("  ➜ Adicionando slide de título...")
    add_title_slide(prs)

    print("  ➜ Adicionando Sumário Executivo...")
    add_sumario_executivo(prs, 2)

    print("  ➜ Adicionando Scope...")
    add_scope(prs, 3)

    print("  ➜ Adicionando Objetivos...")
    add_objetivos(prs, 4)

    print("  ➜ Adicionando Timeline...")
    add_timeline(prs, 5)

    print("  ➜ Adicionando Matriz de Stakeholders...")
    add_stakeholders(prs, 6)

    print("  ➜ Adicionando Matriz de Recursos...")
    add_recursos(prs, 7)

    print("  ➜ Adicionando Matriz RACI...")
    add_raci(prs, 8)

    print("  ➜ Adicionando Planeamento...")
    add_planeamento(prs, 9)

    print("  ➜ Adicionando Conclusões...")
    add_conclusoes(prs, 10)

    print("  ➜ Adicionando Bibliografia...")
    add_bibliografia(prs, 11)

    # Save presentation
    output_file = '/vercel/sandbox/Apresentacao_Gestao_Projetos_PBL_CBL_SBL.pptx'
    prs.save(output_file)

    print(f"\n✅ Apresentação criada com sucesso!")
    print(f"📁 Arquivo: {output_file}")
    print(f"📊 Total de slides: 11")
    print(f"⏱️  Tempo estimado de apresentação: 8-10 minutos")
    print("\n🎯 A apresentação inclui:")
    print("   • Design profissional com cores da Universidade Europeia")
    print("   • Todas as peças técnicas requeridas")
    print("   • Elementos visuais interativos")
    print("   • Matrizes e tabelas formatadas")
    print("   • Estrutura clara para apresentação de 10 minutos")

if __name__ == "__main__":
    main()
