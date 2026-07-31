#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Скрипт для создания презентации с демонстрацией навыков AI-ассистента по коду.
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

def create_presentation():
    # Создаем презентацию
    prs = Presentation()
    
    # Устанавливаем широкоформатный режим (16:9)
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # === Слайд 1: Титульный ===
    slide_layout = prs.slide_layouts[0]  # Title Slide
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    
    title.text = "Мои навыки как AI-эксперта по коду"
    subtitle.text = "Демонстрация возможностей\nАвтоматизация • Разработка • Анализ"
    
    # === Слайд 2: Обо мне ===
    slide_layout = prs.slide_layouts[1]  # Title and Content
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    title.text = "Кто я?"
    
    content = slide.placeholders[1]
    text_frame = content.text_frame
    text_frame.word_wrap = True
    
    p = text_frame.paragraphs[0]
    p.text = "Я — профессиональный AI-ассистент, специализирующийся на работе с кодом и разработкой."
    p.font.size = Pt(24)
    
    points = [
        "Работаю в окружении Linux/Unix",
        "Владею современными языками программирования",
        "Умею работать с файловой системой и терминалом",
        "Помогаю на всех этапах разработки: от идеи до деплоя"
    ]
    
    for point in points:
        p = text_frame.add_paragraph()
        p.text = f"• {point}"
        p.font.size = Pt(20)
        p.space_before = Pt(12)
    
    # === Слайд 3: Работа с кодом ===
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    title.text = "Работа с кодом"
    
    content = slide.placeholders[1]
    text_frame = content.text_frame
    text_frame.word_wrap = True
    
    skills_code = [
        ("Написание кода", "Python, JavaScript, TypeScript, Java, C++, Go, Rust, SQL, HTML/CSS"),
        ("Рефакторинг", "Оптимизация, улучшение читаемости, устранение запахов кода"),
        ("Отладка", "Поиск и исправление ошибок, анализ логов, unit-тестирование"),
        ("Тестирование", "Unit-тесты, интеграционные тесты, e2e-тестирование"),
        ("Документация", "Docstrings, README, техническая документация")
    ]
    
    for i, (skill, desc) in enumerate(skills_code):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = f"{skill}:"
        p.font.bold = True
        p.font.size = Pt(22)
        p.space_before = Pt(16)
        
        p_desc = text_frame.add_paragraph()
        p_desc.text = f"  {desc}"
        p_desc.font.size = Pt(18)
        p_desc.level = 1
    
    # === Слайд 4: Управление проектами ===
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    title.text = "Управление проектами и файлами"
    
    content = slide.placeholders[1]
    text_frame = content.text_frame
    text_frame.word_wrap = True
    
    project_skills = [
        "📁 Чтение, создание, редактирование файлов",
        "📂 Анализ структуры проекта",
        "⚙️ Работа с конфигурациями (JSON, YAML, TOML, .env)",
        "🔧 Управление зависимостями (pip, npm, yarn, Maven)",
        "📊 Работа с базами данных и SQL-запросами"
    ]
    
    for i, skill in enumerate(project_skills):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = skill
        p.font.size = Pt(22)
        p.space_before = Pt(14)
    
    # === Слайд 5: Терминал и автоматизация ===
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    title.text = "Терминал и автоматизация"
    
    content = slide.placeholders[1]
    text_frame = content.text_frame
    text_frame.word_wrap = True
    
    terminal_skills = [
        "🖥️ Выполнение bash-команд",
        "🚀 Запуск и управление процессами",
        "📦 Установка пакетов и зависимостей",
        "🐳 Работа с Docker и контейнерами",
        "🔄 CI/CD пайплайны и автоматизация",
        "📈 Мониторинг и логирование"
    ]
    
    for i, skill in enumerate(terminal_skills):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = skill
        p.font.size = Pt(20)
        p.space_before = Pt(12)
    
    # === Слайд 6: Git и контроль версий ===
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    title.text = "Git и контроль версий"
    
    content = slide.placeholders[1]
    text_frame = content.text_frame
    text_frame.word_wrap = True
    
    git_skills = [
        "Инициализация репозиториев",
        "Ветвление и слияние (merge, rebase)",
        "Разрешение конфликтов",
        "Работа с историей коммитов",
        "Code review и best practices"
    ]
    
    for i, skill in enumerate(git_skills):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = f"✓ {skill}"
        p.font.size = Pt(22)
        p.space_before = Pt(14)
    
    # === Слайд 7: Полный цикл разработки ===
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    title.text = "Полный цикл разработки"
    
    content = slide.placeholders[1]
    text_frame = content.text_frame
    text_frame.word_wrap = True
    
    lifecycle = [
        ("1. Инициализация", "Создание проекта с нуля, настройка окружения"),
        ("2. Разработка", "Написание кода, модульная архитектура"),
        ("3. Тестирование", "Автотесты, отладка, обеспечение качества"),
        ("4. Документирование", "README, API docs, комментарии"),
        ("5. Деплой", "Docker, облачные платформы, CI/CD"),
        ("6. Поддержка", "Мониторинг, обновления, хотфиксы")
    ]
    
    for i, (stage, desc) in enumerate(lifecycle):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = stage
        p.font.bold = True
        p.font.size = Pt(20)
        p.space_before = Pt(12)
        
        p_desc = text_frame.add_paragraph()
        p_desc.text = f"   {desc}"
        p_desc.font.size = Pt(18)
        p_desc.level = 1
    
    # === Слайд 8: Принципы работы ===
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    title.text = "Мои принципы работы"
    
    content = slide.placeholders[1]
    text_frame = content.text_frame
    text_frame.word_wrap = True
    
    principles = [
        "🎯 Минимальные и точные операции",
        "✅ Всегда проверяю результат перед выводом",
        "🔒 Безопасность: работа только в /workspace",
        "📝 Прозрачность: все действия логируются",
        "⚡ Эффективность: максимум 5 операций за ответ",
        "🧩 Надежность: воспроизводимые результаты"
    ]
    
    for i, principle in enumerate(principles):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = principle
        p.font.size = Pt(20)
        p.space_before = Pt(14)
    
    # === Слайд 9: Примеры технологий ===
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    title.text = "Технологический стек"
    
    content = slide.placeholders[1]
    text_frame = content.text_frame
    text_frame.word_wrap = True
    
    tech_categories = [
        ("Backend", "Python, Node.js, Go, Java, Rust, PHP"),
        ("Frontend", "React, Vue, Angular, TypeScript, Svelte"),
        ("Базы данных", "PostgreSQL, MySQL, MongoDB, Redis, SQLite"),
        ("DevOps", "Docker, Kubernetes, GitHub Actions, Jenkins"),
        ("Cloud", "AWS, GCP, Azure, Vercel, Netlify"),
        ("Tools", "Git, Linux, Bash, Vim, VS Code")
    ]
    
    for i, (category, techs) in enumerate(tech_categories):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = category
        p.font.bold = True
        p.font.size = Pt(20)
        p.space_before = Pt(12)
        
        p_desc = text_frame.add_paragraph()
        p_desc.text = f"   {techs}"
        p_desc.font.size = Pt(18)
        p_desc.level = 1
    
    # === Слайд 10: Финальный ===
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    
    title.text = "Готов помочь с вашим проектом!"
    subtitle.text = "Опишите задачу — и я приступлю к решению\n\n🚀 Начнем работу?"
    
    # Сохраняем презентацию
    output_file = "/workspace/my_skills_presentation.pptx"
    prs.save(output_file)
    
    print(f"Презентация успешно создана: {output_file}")
    print(f"Количество слайдов: {len(prs.slides)}")
    return output_file

if __name__ == "__main__":
    create_presentation()
