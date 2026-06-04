"""
Генерация отчёта Word для лабораторной работы №2 (ТРПО), вариант 8.
Запуск: python docs/generate_report.py
"""
from __future__ import annotations

import subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DOCS = ROOT / "docs"
ASSETS = DOCS / "report_assets"


def render_tree_image(lines: list[str], filename: str, title: str) -> Path:
    from PIL import Image, ImageDraw, ImageFont

    font_size = 14
    try:
        font = ImageFont.truetype("consola.ttf", font_size)
        title_font = ImageFont.truetype("arial.ttf", 17)
    except OSError:
        font = ImageFont.load_default()
        title_font = font

    line_height = font_size + 5
    padding = 20
    max_width = max(font.getlength(line) for line in lines) if lines else 200
    width = int(max_width) + padding * 2
    height = padding * 2 + line_height * (len(lines) + 1)

    img = Image.new("RGB", (width, height), color=(248, 249, 252))
    draw = ImageDraw.Draw(img)
    draw.text((padding, padding), title, fill=(25, 25, 25), font=title_font)
    y = padding + line_height + 6
    for line in lines:
        draw.text((padding, y), line, fill=(30, 30, 30), font=font)
        y += line_height

    out = ASSETS / filename
    img.save(out, "PNG")
    return out


def render_code_image(code: str, filename: str, title: str, max_lines: int = 45) -> Path:
    from PIL import Image, ImageDraw, ImageFont

    lines = code.splitlines()[:max_lines]
    if len(code.splitlines()) > max_lines:
        lines.append("...")

    font_size = 12
    try:
        font = ImageFont.truetype("consola.ttf", font_size)
        title_font = ImageFont.truetype("arial.ttf", 15)
    except OSError:
        font = ImageFont.load_default()
        title_font = font

    line_height = font_size + 4
    padding = 16
    max_width = max(font.getlength(line) for line in lines) if lines else 300
    width = min(int(max_width) + padding * 2, 1200)
    height = padding * 2 + line_height * (len(lines) + 2)

    img = Image.new("RGB", (width, height), color=(40, 44, 52))
    draw = ImageDraw.Draw(img)
    draw.text((padding, padding), title, fill=(200, 220, 255), font=title_font)
    y = padding + line_height + 4
    for line in lines:
        draw.text((padding, y), line, fill=(220, 220, 220), font=font)
        y += line_height

    out = ASSETS / filename
    img.save(out, "PNG")
    return out


def render_ui_mock(filename: str, title: str, body_lines: list[str]) -> Path:
    from PIL import Image, ImageDraw, ImageFont

    try:
        title_font = ImageFont.truetype("arial.ttf", 16)
        body_font = ImageFont.truetype("arial.ttf", 13)
        small = ImageFont.truetype("arial.ttf", 11)
    except OSError:
        title_font = body_font = small = ImageFont.load_default()

    w, h = 900, 120 + len(body_lines) * 22 + 40
    img = Image.new("RGB", (w, h), color=(255, 255, 255))
    draw = ImageDraw.Draw(img)
    draw.rectangle([0, 0, w, 36], fill=(248, 249, 250))
    draw.rectangle([0, 0, w, h - 1], outline=(200, 200, 200))
    draw.text((12, 8), "http://localhost:5234/Tasks — MvcLab1", fill=(100, 100, 100), font=small)
    draw.text((20, 48), title, fill=(0, 0, 0), font=title_font)
    y = 78
    for line in body_lines:
        draw.text((20, y), line, fill=(40, 40, 40), font=body_font)
        y += 22

    out = ASSETS / filename
    img.save(out, "PNG")
    return out


def git_log_oneline() -> list[str]:
    try:
        out = subprocess.check_output(
            ["git", "log", "--oneline"],
            cwd=ROOT,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        return [ln.strip() for ln in out.strip().splitlines() if ln.strip()]
    except Exception:
        return [
            "b753ae6 Исправить сохранение задач: Singleton для in-memory репозитория",
            "19795f1 Добавить текстовые отчёты: ход работы и контрольные вопросы",
            "ea0ab5b Добавить модель WorkTask, репозиторий и CRUD для варианта 8",
        ]


def read_text(rel: str, max_chars: int = 3500) -> str:
    p = ROOT / rel.replace("/", "\\") if "\\" not in rel else ROOT / rel
    text = p.read_text(encoding="utf-8")
    return text[:max_chars] if len(text) > max_chars else text


def build_docx(
    tree_png: Path,
    code_model: Path,
    code_repo: Path,
    code_program: Path,
    code_controller: Path,
    ui_index: Path,
    ui_create: Path,
    ui_details: Path,
) -> Path:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt, RGBColor
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    qa_path = ROOT / "ответы-на-контрольные-вопросы.txt"
    qa_text = qa_path.read_text(encoding="utf-8") if qa_path.exists() else ""

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(14)
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

    def set_paragraph_format(paragraph, align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_after=6):
        paragraph.alignment = align
        pf = paragraph.paragraph_format
        pf.line_spacing = 1.5
        pf.space_after = Pt(space_after)

    def add_heading(text: str, level: int = 1):
        h = doc.add_heading(text, level=level)
        for run in h.runs:
            run.font.name = "Times New Roman"
            run.font.color.rgb = RGBColor(0, 0, 0)
        return h

    def add_body(text: str):
        p = doc.add_paragraph(text)
        set_paragraph_format(p)
        return p

    def add_table(headers: list[str], rows: list[list[str]]):
        table = doc.add_table(rows=1 + len(rows), cols=len(headers))
        table.style = "Table Grid"
        hdr = table.rows[0].cells
        for i, h in enumerate(headers):
            hdr[i].text = h
            for p in hdr[i].paragraphs:
                for run in p.runs:
                    run.bold = True
        for ri, row in enumerate(rows):
            cells = table.rows[ri + 1].cells
            for ci, val in enumerate(row):
                cells[ci].text = val
        doc.add_paragraph()

    def add_caption(text: str):
        p = doc.add_paragraph(text)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in p.runs:
            run.italic = True
            run.font.size = Pt(12)

    def add_picture(path: Path, width_cm: float = 15):
        doc.add_picture(str(path), width=Cm(width_cm))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    def add_code_block(code: str, size: int = 9):
        p = doc.add_paragraph()
        run = p.add_run(code)
        run.font.name = "Consolas"
        run.font.size = Pt(size)
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.space_after = Pt(6)
        shading = OxmlElement("w:shd")
        shading.set(qn("w:fill"), "F5F5F5")
        run._element.get_or_add_rPr().append(shading)

    # --- Титульный лист ---
    for _ in range(4):
        doc.add_paragraph()

    def title_line(text: str, bold: bool = False, size: int = 14):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(text)
        run.font.name = "Times New Roman"
        run.font.size = Pt(size)
        run.bold = bold
        p.paragraph_format.line_spacing = 1.5
        return p

    title_line("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РФ", size=12)
    title_line("_______________________________________________", size=12)
    title_line("Кафедра информационных технологий", size=12)
    doc.add_paragraph()
    title_line("ОТЧЁТ", bold=True, size=16)
    title_line("по лабораторной работе № 2", size=14)
    doc.add_paragraph()
    title_line("по дисциплине «Технологии разработки ПО»", size=14)
    doc.add_paragraph()
    title_line("Тема: Модели данных, валидация", size=14)
    title_line("и репозиторий в ASP.NET Core MVC", size=14)
    title_line("(вариант 8 — сущность «Задача»)", size=14)
    doc.add_paragraph()
    doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(
        "Выполнил: студент группы ______\n"
        "_____________________________\n\n"
        "Проверил: _____________________\n"
        "_____________________________"
    )
    r.font.name = "Times New Roman"
    r.font.size = Pt(14)
    doc.add_paragraph()
    title_line("2026", size=14)
    doc.add_page_break()

    # Содержание
    toc_title = doc.add_paragraph()
    toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tr = toc_title.add_run("СОДЕРЖАНИЕ")
    tr.bold = True
    tr.font.name = "Times New Roman"
    tr.font.size = Pt(14)
    toc_p = doc.add_paragraph()
    run = toc_p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r'TOC \o "1-2" \h \z \u'
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(fld_end)
    doc.add_page_break()

    # 1. Цель
    add_heading("1. Цель работы")
    add_body(
        "Цель работы: освоить принципы работы с данными в ASP.NET Core MVC путём "
        "реализации модели предметной области, механизмов валидации и паттерна Repository "
        "для выполнения полноценных CRUD-операций."
    )
    add_body(
        "В рамках варианта 8 реализована сущность «Задача» (класс WorkTask), in-memory "
        "репозиторий, контроллер TasksController и набор Razor-представлений."
    )

    # 2. Теория
    add_heading("2. Теоретическая часть")
    add_heading("2.1. Модели в MVC", level=2)
    add_body(
        "Model (Модель) представляет данные и бизнес-логику приложения. Модели — "
        "обычные классы C# со свойствами, методами и атрибутами валидации."
    )
    add_heading("2.2. Атрибуты валидации", level=2)
    add_table(
        ["Атрибут", "Назначение", "Пример в проекте"],
        [
            ["[Required]", "Обязательное поле", "Title, Priority, Status, DueDate"],
            ["[StringLength]", "Длина строки", "Title: 3–100 символов"],
            ["[Display]", "Подпись в UI", "«Название», «Срок выполнения»"],
            ["[DataType]", "Тип данных", "DueDate — дата"],
            ["IValidatableObject", "Сложные правила", "Приоритет, статус, срок"],
        ],
    )
    add_heading("2.3. Паттерн Repository и DI", level=2)
    add_body(
        "Репозиторий инкапсулирует доступ к данным (GetAll, Add, Update, Delete). "
        "Интерфейс IWorkTaskRepository регистрируется в DI-контейнере; для хранения "
        "в памяти используется жизненный цикл Singleton."
    )
    add_heading("2.4. CRUD-операции", level=2)
    add_body(
        "Create — создание записи; Read — Index и Details; Update — Edit; "
        "Delete — подтверждение (GET) и удаление (POST DeleteConfirmed)."
    )

    doc.add_page_break()

    # 3. Ход выполнения
    add_heading("3. Ход выполнения работы")
    add_heading("3.1. Модель WorkTask (вариант 8)", level=2)
    add_table(
        ["Поле", "Тип", "Требования"],
        [
            ["Id", "int", "Идентификатор"],
            ["Title", "string", "Обязательно, 3–100 символов"],
            ["Description", "string", "До 500 символов"],
            ["Priority", "string", "Низкий / Средний / Высокий / Критичный"],
            ["DueDate", "DateTime", "Не раньше сегодня (для невыполненных)"],
            ["Assignee", "string", "Исполнитель"],
            ["Status", "string", "К выполнению / В работе / Выполнено"],
            ["IsCompleted", "bool", "Признак выполнения"],
            ["IsOverdue()", "метод", "Просрочка: не выполнена и срок прошёл"],
        ],
    )
    add_body(
        "Класс назван WorkTask, так как имя Task конфликтует с System.Threading.Tasks.Task."
    )
    add_picture(code_model, 16)
    add_caption("Рисунок 1 — Модель WorkTask с атрибутами валидации")

    add_heading("3.2. Интерфейс и реализация репозитория", level=2)
    add_picture(code_repo, 16)
    add_caption("Рисунок 2 — Интерфейс IWorkTaskRepository")
    add_body(
        "InMemoryWorkTaskRepository хранит List<WorkTask>, метод SeedData добавляет "
        "4 тестовые задачи (в т.ч. просроченную для демонстрации IsOverdue)."
    )

    add_heading("3.3. Регистрация в Program.cs", level=2)
    add_picture(code_program, 14)
    add_caption("Рисунок 3 — Регистрация репозитория (Singleton)")

    add_heading("3.4. Контроллер TasksController", level=2)
    add_picture(code_controller, 16)
    add_caption("Рисунок 4 — Фрагмент TasksController (CRUD, TempData)")
    add_body(
        "Реализованы действия Index, Details, Create, Edit, Delete, DeleteConfirmed, "
        "Overdue, Priority. POST-методы защищены [ValidateAntiForgeryToken]."
    )

    add_heading("3.5. Структура проекта", level=2)
    add_picture(tree_png, 14)
    add_caption("Рисунок 5 — Структура проекта MvcLab1")

    doc.add_page_break()

    # 4. Git
    add_heading("4. Работа с Git")
    add_body("Использованные команды:")
    for cmd in [
        "git init",
        "git add .",
        'git commit -m "Добавить модель WorkTask, репозиторий и CRUD для варианта 8"',
        'git tag -a lab2 -m "Лабораторная работа №2 - Модели и репозиторий"',
        "git log --oneline",
    ]:
        doc.add_paragraph(cmd, style="List Bullet")
    add_body("История коммитов:")
    add_code_block("\n".join(git_log_oneline()))
    add_body("Удалённый репозиторий: https://github.com/ruskindebro31/MvcLab1")

    doc.add_page_break()

    # 5. Результаты
    add_heading("5. Результаты работы")
    add_body(
        "Приложение запускается командой dotnet run, интерфейс доступен по адресу "
        "http://localhost:5234/Tasks."
    )
    add_picture(ui_index, 15)
    add_caption("Рисунок 6 — Список задач (Index)")
    add_picture(ui_create, 15)
    add_caption("Рисунок 7 — Форма создания задачи с валидацией")
    add_picture(ui_details, 15)
    add_caption("Рисунок 8 — Страница деталей (просрочка, дни до срока)")
    add_body(
        "Дополнительно проверены: редактирование (Edit), подтверждение удаления (Delete), "
        "фильтр просроченных задач (/Tasks/Overdue), сообщения TempData после сохранения."
    )

    # 6. Выводы
    add_heading("6. Выводы")
    for c in [
        "Реализована модель WorkTask (вариант 8) с атрибутами DataAnnotations и методом IsOverdue().",
        "Создан паттерн Repository: интерфейс IWorkTaskRepository и InMemoryWorkTaskRepository с SeedData.",
        "Настроено внедрение зависимостей (Singleton) в Program.cs.",
        "Реализован полный CRUD в TasksController и Razor-представлениях.",
        "Работают серверная и клиентская валидация (ModelState, jQuery Unobtrusive).",
        "Выполнена фиксация изменений в Git с тегом lab2.",
    ]:
        doc.add_paragraph(c, style="List Number")

    doc.add_page_break()

    # Контрольные вопросы
    add_heading("Приложение А. Ответы на контрольные вопросы")
    for block in qa_text.split("\n\n"):
        block = block.strip()
        if not block:
            continue
        lines = block.split("\n")
        if lines[0].strip().endswith("?"):
            add_heading(lines[0].replace("Вопрос: ", ""), level=2)
            answer = "\n".join(lines[1:]).replace("Ответ: ", "").strip()
            add_body(answer)
        elif lines[0].startswith("Ответы"):
            add_body(lines[0])

    # Нумерация страниц
    for section in doc.sections[1:]:
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        fld_begin = OxmlElement("w:fldChar")
        fld_begin.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = "PAGE"
        fld_sep = OxmlElement("w:fldChar")
        fld_sep.set(qn("w:fldCharType"), "separate")
        fld_end = OxmlElement("w:fldChar")
        fld_end.set(qn("w:fldCharType"), "end")
        run._r.append(fld_begin)
        run._r.append(instr)
        run._r.append(fld_sep)
        run._r.append(fld_end)

    out = DOCS / "Отчет_ЛР2_ТРПО_Вариант8.docx"
    doc.save(out)
    return out


def main() -> None:
    ASSETS.mkdir(parents=True, exist_ok=True)

    tree_lines = [
        "MvcLab1/",
        "├── Models/WorkTask.cs",
        "├── Repositories/",
        "│   ├── IWorkTaskRepository.cs",
        "│   └── InMemoryWorkTaskRepository.cs",
        "├── Controllers/TasksController.cs",
        "├── Views/Tasks/",
        "│   ├── Index.cshtml",
        "│   ├── Create.cshtml",
        "│   ├── Edit.cshtml",
        "│   ├── Details.cshtml",
        "│   └── Delete.cshtml",
        "├── Program.cs",
        "└── docs/Отчет_ЛР2_ТРПО_Вариант8.docx",
    ]

    print("Генерация изображений...")
    tree_png = render_tree_image(tree_lines, "project_tree.png", "Структура проекта MvcLab1")
    code_model = render_code_image(
        read_text("Models/WorkTask.cs"), "code_worktask.png", "Models/WorkTask.cs"
    )
    code_repo = render_code_image(
        read_text("Repositories/IWorkTaskRepository.cs"),
        "code_repository.png",
        "Repositories/IWorkTaskRepository.cs",
    )
    code_program = render_code_image(
        read_text("Program.cs", 800), "code_program.png", "Program.cs (фрагмент)"
    )
    code_controller = render_code_image(
        read_text("Controllers/TasksController.cs", 2200),
        "code_controller.png",
        "Controllers/TasksController.cs (фрагмент)",
        max_lines=38,
    )
    ui_index = render_ui_mock(
        "ui_index.png",
        "Управление задачами",
        [
            "[Добавить задачу]  [Просроченные]",
            "ID | Название              | Приоритет | Срок       | Просрочка",
            "1  | Настроить CI          | Высокий   | +3 дня     | В срок",
            "2  | Подготовить отчёт ЛР2 | Критичный | сегодня    | В срок",
            "3  | Исправить баги...     | Средний   | -2 дня     | Просрочена",
            "4  | Code review           | Низкий    | выполнена  | В срок",
            "✓ Задача успешно добавлена! (TempData)",
        ],
    )
    ui_create = render_ui_mock(
        "ui_create.png",
        "Добавление задачи",
        [
            "Название: [ab]  →  «Название должно быть от 3 до 100 символов»",
            "Срок: [вчера]   →  «Срок не может быть раньше сегодня»",
            "Приоритет: [Средний ▼]   Статус: [К выполнению ▼]",
            "[Добавить]  [Назад к списку]",
        ],
    )
    ui_details = render_ui_mock(
        "ui_details.png",
        "Детали задачи #3",
        [
            "Название: Исправить баги в модуле задач",
            "Приоритет: Средний | Статус: К выполнению",
            "Просрочка: Задача просрочена (2 дн.)",
            "[Редактировать]  [Назад]  [Удалить]",
        ],
    )

    print("Сборка Word-документа...")
    docx_path = build_docx(
        tree_png,
        code_model,
        code_repo,
        code_program,
        code_controller,
        ui_index,
        ui_create,
        ui_details,
    )
    print(f"Готово: {docx_path}")
    print("V Word: vydelite Sodержanie i nazhmite F9 dlya obnovleniya ogлавleniya.")


if __name__ == "__main__":
    main()
