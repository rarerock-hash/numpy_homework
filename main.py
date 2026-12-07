from pathlib import Path

import numpy as np
import pandas as pd


# Шляхи до файлів проєкту

BASE_DIR = Path(__file__).resolve().parent

INPUT_FILE = BASE_DIR / "data" / "employees.csv"

OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(exist_ok=True)

CSV_FILE = OUTPUT_DIR / "employees_processed.csv"
EXCEL_FILE = OUTPUT_DIR / "employees_processed.xlsx"


# 1. Читання CSV-файлу

print("\n1. Читання CSV-файлу")
print("=" * 60)

employee_dtype = [
    ("id", "int64"),
    ("age", "int64"),
    ("experience", "float64"),
    ("salary", "float64"),
    ("department_id", "int64"),
    ("projects_count", "int64"),
    ("rating", "float64"),
    ("bonus", "float64")
]

employees = np.loadtxt(
    INPUT_FILE,
    delimiter=",",
    skiprows=1,
    dtype=employee_dtype,
    encoding="utf-8"
)

print("Кількість рядків:", len(employees))
print("Кількість стовпців:", len(employees.dtype.names))
print("Типи даних:", employees.dtype)

print("\nПочаткові дані:")

np.set_printoptions(threshold=np.inf)

print(employees)


# 2. Обробка даних

print("\n2. Обробка даних")
print("=" * 60)

# Видалення стовпця department_id

columns = [
    name for name in employees.dtype.names
    if name != "department_id"
]

# Створення нового структурованого масиву

processed_dtype = [
    (name, employees.dtype[name])
    for name in columns
]

processed_employees = np.empty(
    len(employees),
    dtype=processed_dtype
)

for name in columns:
    processed_employees[name] = employees[name]

print("Видалений стовпець: department_id")
print("Кількість рядків:", len(processed_employees))
print("Кількість стовпців:", len(columns))
print("Назви стовпців:", columns)

print("\nОброблені дані:")
print(processed_employees)


# 3. Збереження результатів у CSV

print("\n3. Збереження результатів у CSV")
print("=" * 60)

np.savetxt(
    CSV_FILE,
    processed_employees,
    delimiter=";",
    header=";".join(columns),
    comments="",
    fmt=[
        "%d",
        "%d",
        "%.1f",
        "%.2f",
        "%d",
        "%.1f",
        "%.2f"
    ],
    encoding="utf-8"
)

print("CSV-файл успішно створено:")
print(CSV_FILE)


# Повторне читання збереженого CSV-файлу

loaded_employees = np.loadtxt(
    CSV_FILE,
    delimiter=";",
    skiprows=1,
    dtype=processed_dtype,
    encoding="utf-8"
)

print("\nПеревірка повторного читання CSV:")
print("Кількість рядків:", len(loaded_employees))
print("Кількість стовпців:", len(loaded_employees.dtype.names))

# Перевірка відповідності даних

if np.array_equal(processed_employees, loaded_employees):
    print("Перевірка CSV успішна: дані збігаються.")
else:
    raise ValueError("Помилка: дані CSV не збігаються.")


# 4. Збереження результатів в Excel

print("\n4. Збереження результатів в Excel")
print("=" * 60)

# Перетворення NumPy-масиву в Pandas DataFrame

df = pd.DataFrame(processed_employees)

# Запис даних у файл Excel

with pd.ExcelWriter(
    EXCEL_FILE,
    engine="openpyxl"
) as writer:

    df.to_excel(
        writer,
        sheet_name="Employees",
        index=False
    )

    worksheet = writer.sheets["Employees"]

    # Формати числових стовпців

    number_formats = {
        "id": "0",
        "age": "0",
        "experience": "0.0",
        "salary": "0.00",
        "projects_count": "0",
        "rating": "0.0",
        "bonus": "0.00"
    }

    for column_index, column_name in enumerate(
        columns,
        start=1
    ):
        for row in worksheet.iter_rows(
            min_row=2,
            min_col=column_index,
            max_col=column_index
        ):
            row[0].number_format = number_formats[column_name]

    # Налаштування ширини стовпців

    for column_cells in worksheet.columns:
        column_letter = column_cells[0].column_letter

        max_length = max(
            len(str(cell.value))
            for cell in column_cells
        )

        worksheet.column_dimensions[column_letter].width = (
            max_length + 4
        )

    # Закріплення заголовків та додавання фільтрів

    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions

print("Excel-файл успішно створено:")
print(EXCEL_FILE)


# 5. Підсумкова інформація

print("\n5. Результати виконання")
print("=" * 60)

print("Початкова кількість рядків:", len(employees))
print("Початкова кількість стовпців:", len(employees.dtype.names))

print("Оброблена кількість рядків:", len(processed_employees))
print("Оброблена кількість стовпців:", len(columns))

print("Стовпець department_id видалено.")
print("CSV-файл створено та перевірено.")
print("Excel-файл створено.")

print("\n" + "=" * 60)
print("Усі завдання успішно виконано!")
print("=" * 60)