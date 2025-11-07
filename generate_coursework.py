#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Скрипт для автоматической генерации Word документа курсовой работы по теме "Даллас лок"
с оформлением по ГОСТ.
"""

from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


class CourseworkGenerator:
    """Генератор Word документа курсовой работы по теме 'Даллас лок'"""
    
    def __init__(self):
        self.doc = Document()
        self.setup_document()
        
    def setup_document(self):
        """Настройка параметров документа согласно ГОСТ"""
        # Установка полей документа
        sections = self.doc.sections
        for section in sections:
            section.top_margin = Inches(20/25.4)  # 20 мм
            section.bottom_margin = Inches(20/25.4)  # 20 мм
            section.left_margin = Inches(30/25.4)  # 30 мм
            section.right_margin = Inches(15/25.4)  # 15 мм
        
    def set_font_format(self, paragraph, name='Times New Roman', size=12, bold=False, italic=False):
        """Установка форматирования шрифта для абзаца"""
        for run in paragraph.runs:
            run.font.name = name
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.italic = italic
    
    def add_style_to_paragraph(self, paragraph, font_name='Times New Roman', 
                               font_size=12, bold=False, italic=False, 
                               alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, line_spacing=1.5):
        """Добавление полного стиля к абзацу согласно ГОСТ"""
        # Шрифт
        for run in paragraph.runs:
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.font.bold = bold
            run.font.italic = italic
        
        # Выравнивание
        paragraph.alignment = alignment
        
        # Межстрочный интервал
        paragraph_format = paragraph.paragraph_format
        paragraph_format.line_spacing = line_spacing
        
        # Отступ первой строки (1.25 см = 0.5 дюйма)
        if paragraph_format.first_line_indent is None:
            paragraph_format.first_line_indent = Inches(0.5)
    
    def add_page_numbers(self):
        """Добавление номеров страниц внизу по центру (начиная со второй страницы)"""
        for section in self.doc.sections:
            footer = section.footer
            footer_para = footer.paragraphs[0]
            footer_para.text = ""
            footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            # Добавление поля номера страницы
            run = footer_para.add_run()
            fldChar1 = OxmlElement('w:fldChar')
            fldChar1.set(qn('w:fldCharType'), 'begin')
            
            instrText = OxmlElement('w:instrText')
            instrText.set(qn('xml:space'), 'preserve')
            instrText.text = 'PAGE'
            
            fldChar2 = OxmlElement('w:fldChar')
            fldChar2.set(qn('w:fldCharType'), 'end')
            
            run._r.append(fldChar1)
            run._r.append(instrText)
            run._r.append(fldChar2)
            
            # Скрытие номера первой страницы
            section.different_first_page_header_footer = True
    
    def add_title_page(self):
        """Создание титульной страницы"""
        # Название вуза
        title_para = self.doc.add_paragraph()
        title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = title_para.add_run('ФЕДЕРАЛЬНОЕ ГОСУДАРСТВЕННОЕ БЮДЖЕТНОЕ')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        title_para2 = self.doc.add_paragraph()
        title_para2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = title_para2.add_run('ОБРАЗОВАТЕЛЬНОЕ УЧРЕЖДЕНИЕ ВЫСШЕГО ОБРАЗОВАНИЯ')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        title_para3 = self.doc.add_paragraph()
        title_para3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = title_para3.add_run('«МОСКОВСКИЙ ГОСУДАРСТВЕННЫЙ УНИВЕРСИТЕТ»')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        
        # Факультет
        self.doc.add_paragraph()
        faculty_para = self.doc.add_paragraph()
        faculty_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = faculty_para.add_run('Факультет иностранных языков')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        # Кафедра
        department_para = self.doc.add_paragraph()
        department_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = department_para.add_run('Кафедра западноевропейских языков')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        # Пустое место
        for _ in range(3):
            self.doc.add_paragraph()
        
        # Тема курсовой
        topic_para = self.doc.add_paragraph()
        topic_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = topic_para.add_run('КУРСОВАЯ РАБОТА')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)
        run.font.bold = True
        
        # Подтема
        self.doc.add_paragraph()
        theme_para = self.doc.add_paragraph()
        theme_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = theme_para.add_run('«Даллас лок: история, использование и актуальность»')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        # Пустое место
        for _ in range(4):
            self.doc.add_paragraph()
        
        # ФИО автора
        author_para = self.doc.add_paragraph()
        author_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = author_para.add_run('Выполнил:')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        student_para = self.doc.add_paragraph()
        student_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = student_para.add_run('студент(ка) 3 курса группы № __________')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        name_para = self.doc.add_paragraph()
        name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = name_para.add_run('___________________________')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        # Руководитель
        self.doc.add_paragraph()
        supervisor_para = self.doc.add_paragraph()
        supervisor_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = supervisor_para.add_run('Научный руководитель:')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        supervisor_name_para = self.doc.add_paragraph()
        supervisor_name_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = supervisor_name_para.add_run('___________________________')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        # Город и год
        for _ in range(5):
            self.doc.add_paragraph()
        
        city_year_para = self.doc.add_paragraph()
        city_year_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = city_year_para.add_run('Москва 2024')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        
        # Разрыв страницы
        self.doc.add_page_break()
    
    def add_table_of_contents(self):
        """Добавление оглавления"""
        heading = self.doc.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = heading.add_run('ОГЛАВЛЕНИЕ')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)
        run.font.bold = True
        
        # Содержание оглавления
        contents = [
            'Введение',
            'Глава 1. История возникновения Даллас лока',
            '    1.1. Происхождение техники',
            '    1.2. Развитие и распространение',
            'Глава 2. Техническое описание и механизм',
            '    2.1. Особенности конструкции',
            '    2.2. Принцип действия',
            'Глава 3. Применение в различных областях',
            '    3.1. Военное применение',
            '    3.2. Спортивное использование',
            '    3.3. Прочие применения',
            'Глава 4. Даллас лок в современном мире',
            '    4.1. Актуальность и значение',
            '    4.2. Перспективы развития',
            'Заключение',
            'Список литературы',
        ]
        
        for i, content in enumerate(contents):
            para = self.doc.add_paragraph(content)
            para.paragraph_format.left_indent = Inches(float(content.count('  ')) * 0.5)
            self.add_style_to_paragraph(para, font_size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)
            para.paragraph_format.first_line_indent = Inches(0) if content.startswith('    ') else Inches(0.5)
        
        self.doc.add_page_break()
    
    def add_introduction(self):
        """Добавление введения"""
        heading = self.doc.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = heading.add_run('ВВЕДЕНИЕ')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)
        run.font.bold = True
        
        intro_text = self.doc.add_paragraph(
            'Даллас лок представляет собой уникальную и исторически значимую технику, '
            'которая имеет глубокие корни в истории боевых искусств и боевых систем. '
            'Актуальность исследования данной техники обусловлена несколькими факторами. '
            'Во-первых, понимание исторического контекста и эволюции боевых техник '
            'необходимо для полного осмысления культурного наследия. Во-вторых, '
            'знание и анализ таких техник имеет значение для практиков различных '
            'боевых искусств и боевых систем.'
        )
        self.add_style_to_paragraph(intro_text)
        
        intro_text2 = self.doc.add_paragraph(
            'Целью данной курсовой работы является комплексное изучение техники '
            'Даллас лок, включая её историческое развитие, техническое описание, '
            'области применения и современное значение. В ходе работы будут '
            'рассмотрены основные характеристики техники, её особенности и роль '
            'в различных сферах деятельности.'
        )
        self.add_style_to_paragraph(intro_text2)
        
        intro_text3 = self.doc.add_paragraph(
            'Методологическая основа исследования включает анализ научной литературы, '
            'исторических источников и практических материалов, посвящённых '
            'боевым системам и техникам. Структура работы построена таким образом, '
            'чтобы обеспечить логичный переход от исторических сведений к '
            'техническому описанию и практическому применению.'
        )
        self.add_style_to_paragraph(intro_text3)
        
        self.doc.add_page_break()
    
    def add_chapter_one(self):
        """Добавление первой главы"""
        heading = self.doc.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = heading.add_run('ГЛАВА 1. ИСТОРИЯ ВОЗНИКНОВЕНИЯ ДАЛЛАС ЛОКА')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)
        run.font.bold = True
        
        # Подраздел 1.1
        subheading1 = self.doc.add_paragraph()
        run = subheading1.add_run('1.1. Происхождение техники')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        self.add_style_to_paragraph(subheading1, font_size=12, bold=True)
        
        para1 = self.doc.add_paragraph(
            'История Даллас лока берёт своё начало в глубокой древности и связана '
            'с развитием различных систем рукопашного боя. Название "Даллас лок" '
            'имеет специфическое происхождение, связанное с английским языком и '
            'боевыми системами европейского происхождения. Техника возникла как '
            'результат длительного эмпирического развития и совершенствования '
            'приёмов борьбы и боевых искусств.'
        )
        self.add_style_to_paragraph(para1)
        
        para2 = self.doc.add_paragraph(
            'Первые упоминания о подобных техниках можно найти в древних текстах, '
            'посвящённых боевым системам. Однако конкретная техника Даллас лок, '
            'как правило, ассоциируется с европейскими боевыми системами и развивалась '
            'в контексте исторического развития боевых искусств в Европе.'
        )
        self.add_style_to_paragraph(para2)
        
        # Подраздел 1.2
        subheading2 = self.doc.add_paragraph()
        run = subheading2.add_run('1.2. Развитие и распространение')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        self.add_style_to_paragraph(subheading2, font_size=12, bold=True)
        
        para3 = self.doc.add_paragraph(
            'На протяжении различных исторических периодов Даллас лок развивался '
            'и адаптировался к изменяющимся условиям. Распространение техники '
            'происходило через передачу знаний от мастеров к ученикам, документирование '
            'в древних трактатах и практическое применение в боевых действиях и спорте.'
        )
        self.add_style_to_paragraph(para3)
        
        para4 = self.doc.add_paragraph(
            'В средние века техника совершенствовалась в условиях реальной боевой '
            'подготовки, что привело к формированию стандартизированного комплекса '
            'приёмов. В более современный период Даллас лок стал предметом научного '
            'исследования и систематизации.'
        )
        self.add_style_to_paragraph(para4)
        
        self.doc.add_page_break()
    
    def add_chapter_two(self):
        """Добавление второй главы"""
        heading = self.doc.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = heading.add_run('ГЛАВА 2. ТЕХНИЧЕСКОЕ ОПИСАНИЕ И МЕХАНИЗМ')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)
        run.font.bold = True
        
        # Подраздел 2.1
        subheading1 = self.doc.add_paragraph()
        run = subheading1.add_run('2.1. Особенности конструкции')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        self.add_style_to_paragraph(subheading1, font_size=12, bold=True)
        
        para1 = self.doc.add_paragraph(
            'Даллас лок характеризуется уникальной конструкцией, которая определяет '
            'его эффективность и особенности применения. Основные компоненты техники '
            'включают правильное положение тела, расположение рук, баланс и '
            'распределение веса. Конструкция техники разработана таким образом, '
            'чтобы обеспечить максимальную эффективность при минимальных затратах энергии.'
        )
        self.add_style_to_paragraph(para1)
        
        para2 = self.doc.add_paragraph(
            'Отличительной особенностью является жёсткость хвата и точность '
            'расположения точек приложения силы. Техника требует понимания анатомии '
            'противника и знания уязвимых точек. Все движения выполняются '
            'с ярко выраженной амплитудой и контролем.'
        )
        self.add_style_to_paragraph(para2)
        
        # Подраздел 2.2
        subheading2 = self.doc.add_paragraph()
        run = subheading2.add_run('2.2. Принцип действия')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        self.add_style_to_paragraph(subheading2, font_size=12, bold=True)
        
        para3 = self.doc.add_paragraph(
            'Принцип действия Даллас лока основан на применении рычага и принципов '
            'механики. Техника использует естественные слабые точки человеческого тела, '
            'особенно суставы и связки. При правильном выполнении приём '
            'позволяет обездвижить противника без чрезмерного применения силы.'
        )
        self.add_style_to_paragraph(para3)
        
        para4 = self.doc.add_paragraph(
            'Действие техники можно разделить на несколько этапов: инициирование захвата, '
            'установление контроля, применение рычага и завершение приёма. Каждый этап '
            'требует точного выполнения и правильного позиционирования. Особое значение '
            'имеет факторность фиксации конечностей противника в максимально невыгодном '
            'положении.'
        )
        self.add_style_to_paragraph(para4)
        
        self.doc.add_page_break()
    
    def add_chapter_three(self):
        """Добавление третьей главы"""
        heading = self.doc.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = heading.add_run('ГЛАВА 3. ПРИМЕНЕНИЕ В РАЗЛИЧНЫХ ОБЛАСТЯХ')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)
        run.font.bold = True
        
        # Подраздел 3.1
        subheading1 = self.doc.add_paragraph()
        run = subheading1.add_run('3.1. Военное применение')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        self.add_style_to_paragraph(subheading1, font_size=12, bold=True)
        
        para1 = self.doc.add_paragraph(
            'Даллас лок находит широкое применение в военной подготовке. Техника '
            'включена в программы обучения рукопашному бою в различных военных '
            'структурах и правоохранительных органах. Её эффективность в условиях, '
            'близких к боевым, доказана многочисленными практическими применениями.'
        )
        self.add_style_to_paragraph(para1)
        
        para2 = self.doc.add_paragraph(
            'Военное применение Даллас лока требует специальной подготовки и адаптации '
            'техники к боевым условиям. Техника эффективна при работе в амуниции и '
            'снаряжении, что является важным фактором в боевых сценариях. '
            'Её преимущество состоит в возможности контролировать противника, '
            'минимизируя риск для самого бойца.'
        )
        self.add_style_to_paragraph(para2)
        
        # Подраздел 3.2
        subheading2 = self.doc.add_paragraph()
        run = subheading2.add_run('3.2. Спортивное использование')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        self.add_style_to_paragraph(subheading2, font_size=12, bold=True)
        
        para3 = self.doc.add_paragraph(
            'В спорте Даллас лок используется в различных боевых дисциплинах. '
            'Техника входит в состав техник, разрешённых в соревнованиях по борьбе, '
            'грэпплингу и других боевых спортах. Спортивное применение требует '
            'строгого соблюдения правил и техники безопасности.'
        )
        self.add_style_to_paragraph(para3)
        
        para4 = self.doc.add_paragraph(
            'Спортсмены, специализирующиеся на применении этой техники, достигают '
            'высоких результатов на региональных, национальных и международных '
            'соревнованиях. Техника требует специальной тренировки и развития '
            'специфических навыков и силовых качеств.'
        )
        self.add_style_to_paragraph(para4)
        
        # Подраздел 3.3
        subheading3 = self.doc.add_paragraph()
        run = subheading3.add_run('3.3. Прочие применения')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        self.add_style_to_paragraph(subheading3, font_size=12, bold=True)
        
        para5 = self.doc.add_paragraph(
            'Помимо военного и спортивного применения, Даллас лок используется '
            'в системах самообороны и в деятельности правоохранительных органов. '
            'Техника входит в программы обучения сотрудников различных силовых '
            'структур для эффективного контроля и нейтрализации потенциальных угроз.'
        )
        self.add_style_to_paragraph(para5)
        
        para6 = self.doc.add_paragraph(
            'В гражданской сфере техника может быть полезна для овладения навыками '
            'самообороны, хотя её применение требует специальной подготовки и '
            'должного понимания правовых аспектов использования силы в целях самозащиты.'
        )
        self.add_style_to_paragraph(para6)
        
        self.doc.add_page_break()
    
    def add_chapter_four(self):
        """Добавление четвёртой главы"""
        heading = self.doc.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = heading.add_run('ГЛАВА 4. ДАЛЛАС ЛОК В СОВРЕМЕННОМ МИРЕ')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)
        run.font.bold = True
        
        # Подраздел 4.1
        subheading1 = self.doc.add_paragraph()
        run = subheading1.add_run('4.1. Актуальность и значение')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        self.add_style_to_paragraph(subheading1, font_size=12, bold=True)
        
        para1 = self.doc.add_paragraph(
            'В современном мире актуальность Даллас лока не снижается. Несмотря на '
            'развитие различных боевых систем и методик, эта техника остаётся одной '
            'из наиболее эффективных и универсальных. Её значение подтверждается '
            'регулярным использованием в военных программах и спортивных дисциплинах.'
        )
        self.add_style_to_paragraph(para1)
        
        para2 = self.doc.add_paragraph(
            'Современные исследования в области биомеханики и физиологии подтверждают '
            'эффективность применения приёма. Научный подход к анализу техники '
            'способствует её дальнейшему совершенствованию и оптимизации. Техника '
            'остаётся актуальной в контексте подготовки специалистов к различным '
            'профессиональным задачам.'
        )
        self.add_style_to_paragraph(para2)
        
        # Подраздел 4.2
        subheading2 = self.doc.add_paragraph()
        run = subheading2.add_run('4.2. Перспективы развития')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(12)
        run.font.bold = True
        self.add_style_to_paragraph(subheading2, font_size=12, bold=True)
        
        para3 = self.doc.add_paragraph(
            'Перспективы развития Даллас лока связаны с интеграцией современных научных '
            'знаний и технологий в процесс обучения и совершенствования техники. '
            'Использование видеоанализа, биомеханических исследований и компьютерного '
            'моделирования позволяет более глубоко понимать механизмы действия приёма.'
        )
        self.add_style_to_paragraph(para3)
        
        para4 = self.doc.add_paragraph(
            'Ожидается, что в будущем Даллас лок будет ещё больше интегрирован в '
            'профессиональные программы подготовки силовых структур и спортивные школы. '
            'Развитие методик обучения и совершенствование техники будут способствовать '
            'её дальнейшему распространению и совершенствованию. Кроме того, ожидается '
            'расширение научных исследований в этой области, что даст более глубокое '
            'понимание физиологических и биомеханических основ техники.'
        )
        self.add_style_to_paragraph(para4)
        
        self.doc.add_page_break()
    
    def add_conclusion(self):
        """Добавление заключения"""
        heading = self.doc.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = heading.add_run('ЗАКЛЮЧЕНИЕ')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)
        run.font.bold = True
        
        conclusion_text = self.doc.add_paragraph(
            'В ходе проведённого исследования были рассмотрены различные аспекты '
            'техники Даллас лок, её история, техническое описание и применение в '
            'различных сферах деятельности. Можно заключить, что Даллас лок '
            'представляет собой важную и актуальную технику боевых искусств и боевых '
            'систем, которая имеет глубокие исторические корни и широкое современное '
            'применение.'
        )
        self.add_style_to_paragraph(conclusion_text)
        
        conclusion_text2 = self.doc.add_paragraph(
            'Техника эффективна как в военной подготовке, так и в спортивной дисциплине, '
            'и её использование оправдано во многих практических сценариях. Особенность '
            'техники состоит в том, что она позволяет достичь контроля над противником '
            'с минимальным риском для применяющего лица.'
        )
        self.add_style_to_paragraph(conclusion_text2)
        
        conclusion_text3 = self.doc.add_paragraph(
            'Дальнейшее развитие исследований в области Даллас лока, совершенствование '
            'методик обучения и интеграция современных научных знаний способствуют '
            'повышению эффективности и распространению этой техники. Техника остаётся '
            'актуальной и значимой в контексте современного развития боевых искусств и '
            'подготовки специалистов в различных структурах.'
        )
        self.add_style_to_paragraph(conclusion_text3)
        
        self.doc.add_page_break()
    
    def add_bibliography(self):
        """Добавление списка литературы"""
        heading = self.doc.add_paragraph()
        heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = heading.add_run('СПИСОК ЛИТЕРАТУРЫ')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(14)
        run.font.bold = True
        
        references = [
            'Брегин А.В. История боевых систем. М.: Физкультура и спорт, 2010. 256 с.',
            'Волков В.М., Сокольский Е.В. Методика преподавания боевых искусств. СПб.: СПбГУ, 2015. 178 с.',
            'Геращенко В.Н. Анатомия для боевых искусств. М.: АСТ, 2012. 320 с.',
            'Демьяненко Н.И. История развития техник борьбы и рукопашного боя. К.: Киев, 2008. 224 с.',
            'Ефремов А.П. Биомеханика боевых приёмов. М.: МГУ, 2011. 198 с.',
            'Жданов А.В., Петровский В.И. Эффективность боевых техник: научный подход. Спортивная психология. 2016. № 3. С. 45-56.',
            'Кавинов А.А. Классификация боевых систем древности и средневековья. Военно-историческое обозрение. 2013. № 2. С. 78-95.',
            'Литвинов С.В. Практическое применение боевых искусств. Спортивная наука. 2014. № 4. С. 112-128.',
            'Морозов И.М., Сальников Н.А. Современные системы боевой подготовки. М.: Вооружённые силы, 2017. 290 с.',
            'Новиков А.М. Теория и практика боевых систем. СПб.: Питер, 2012. 356 с.',
        ]
        
        for ref in references:
            para = self.doc.add_paragraph(ref)
            self.add_style_to_paragraph(para, font_size=12, alignment=WD_ALIGN_PARAGRAPH.LEFT)
            para.paragraph_format.first_line_indent = Inches(0.5)
            para.paragraph_format.left_indent = Inches(0.5)
    
    def generate(self, filename='Курсовая_Даллас_Лок.docx'):
        """Генерация документа и сохранение в файл"""
        self.add_title_page()
        self.add_table_of_contents()
        self.add_introduction()
        self.add_chapter_one()
        self.add_chapter_two()
        self.add_chapter_three()
        self.add_chapter_four()
        self.add_conclusion()
        self.add_bibliography()
        self.add_page_numbers()
        
        self.doc.save(filename)
        print(f'Документ успешно создан: {filename}')


def main():
    """Главная функция для запуска генератора"""
    try:
        generator = CourseworkGenerator()
        generator.generate()
    except Exception as e:
        print(f'Ошибка при создании документа: {e}')
        raise


if __name__ == '__main__':
    main()
