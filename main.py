import datetime
from docx import Document
import holidays

# Инициализация календаря праздников РФ
ru_holidays = holidays.Russia()

def is_workday(date: datetime.date) -> bool:
    return date.weekday() < 5 and date not in ru_holidays

def next_workday(date: datetime.date) -> datetime.date:
    while not is_workday(date):
        date += datetime.timedelta(days=1)
    return date

def generate_schedule(start_year: int) -> list[datetime.date]:
    start_date = datetime.date(start_year, 9, 1)
    current = next_workday(start_date)
    end_date = datetime.date(start_year + 1, 8, 31)

    work_dates = []
    while current <= end_date:
        work_dates.append(current)
        current += datetime.timedelta(days=1)
        current = next_workday(current)

    schedule = []
    for d in work_dates:
        schedule.extend([d] * 3)
    return schedule

def clean_date_text(text: str) -> str:
    return "".join(text.split())

def parse_date_from_cell(cell_text: str) -> datetime.date | None:
    clean = clean_date_text(cell_text)
    if len(clean) == 8 and clean[2] == '.' and clean[5] == '.':
        try:
            day = int(clean[0:2])
            month = int(clean[3:5])
            year_short = int(clean[6:8])
            year = 2000 + year_short
            return datetime.date(year, month, day)
        except ValueError:
            pass
    return None

def replace_cell_text_preserve_format(cell, new_text: str):
    if cell.paragraphs:
        p = cell.paragraphs[0]
        if p.runs:
            p.runs[0].text = new_text
            for run in p.runs[1:]:
                p._element.remove(run._element)
        else:
            p.text = new_text
    else:
        cell.text = new_text

def main(input_path: str, output_path: str):
    doc = Document(input_path)

    # Определяем исходный год
    start_year = None
    for table in doc.tables:
        for row in table.rows:
            if row.cells:
                d = parse_date_from_cell(row.cells[0].text)
                if d:
                    start_year = d.year
                    break
        if start_year:
            break

    if start_year is None:
        raise ValueError("Не удалось определить год из документа.")

    # Генерация нового графика
    new_schedule = generate_schedule(start_year + 1)
    schedule_index = 0

    # Замена дат во всех таблицах
    for table in doc.tables:
        for row in table.rows:
            if not row.cells:
                continue
            cell = row.cells[0]
            if parse_date_from_cell(cell.text) is not None:
                if schedule_index < len(new_schedule):
                    new_str = new_schedule[schedule_index].strftime("%d.%m.%y")
                    replace_cell_text_preserve_format(cell, new_str)
                    schedule_index += 1
                else:
                    replace_cell_text_preserve_format(cell, "—")

    doc.save(output_path)
    print(f"Документ обновлён: {output_path}")

if __name__ == "__main__":
    main("файл.docx", "файл_обновлённый.docx")