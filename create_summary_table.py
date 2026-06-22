import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

# Данные из первого скриншота
data1 = [
    ["№ РК-15297391", "ЕПСС Карасс: РСЯ, МСК, ОК", "недавно незавизов", "РСЯ", 64050.00, 49, 1166.67, 65.87, 90138, 797, 0.88, 5.65, 18.41],
    ["№ РК-15287956", "Карасс: Поиск, МСК", "недавно незавизов", "Поиск", 24005.18, 2, 9070.38, 103.91, 4556, 180, 4.17, 1.05, 19.4],
    ["№ 70883406", "Карасс: кл. Мастер. МСК, ОК: Таргет. Редактирова... Статистика", "недавно несценные расходы", "Поиск и РСЯ", 8148.80, 2, 3339.67, 41.49, 7221, 161, 2.22, 1.24, 26.43],
    ["№ 70665349", "Карасс: гл. Мастер. МСК, ОК: Переброс. Редактирова... Статистика", "недавно несценные расходы", "Поиск и РСЯ", 14695.26, 5, 2469.06, 102.06, 4464, 116, 2.64, 4.24, 20.7],
    ["№ 70663323", "Карасс: Ретаргетинг, МСК, ОК, 2... Редактирова... Статистика", "одобрено незавизов", "РСЯ", 3608.49, 0, 0.00, 65.19, 3960, 46, 1.16, 0.00, 2.96],
    ["№ 70663309", "Карасс: Ретаргетинг: фиц. МСК, ОК, 2... Редактирова... Статистика", "одобрено незавизов", "РСЯ", 630.43, 0, 0.00, 11.23, 3647, 46, 1.26, 0.00, 8]
]

# Данные из второго скриншота
data2 = [
    ["№ РК-71072754", "Карасс: Мастер, СПБ, ОК: гл. Редактирова... Статистика", "недавно несценные расходы минатора на конверсия", "Поиск и РСЯ", 19773.20, 23, 587.76, 26.54, 24194, 518, 2.14, 4.44, 25.93],
    ["№ РК-71013989", "Карасс: РСЯ, СПБ, ОК, 06-26. Редактирова... Статистика", "недавно незавизов", "РСЯ", 11967.76, 3, 3242.26, 19.80, 79723, 489, 0.61, 0.61, 31.42],
    ["№ 82352085", "Карасс: Поиск, СПБ, ОК Редактирова... Статистика", "недавно незавизов", "Поиск", 22062.00, 0, 0.00, 62.95, 1397, 218, 15.60, 0.00, 19.21],
    ["№ 79617927", "Копия: Карасс: Ретаргетинг, ФиЦ, СПБ, ОК... 4... Редактирова... Статистика", "одобрено незавизов", "РСЯ", 3660.00, 10, 300.00, 12.75, 22021, 169, 0.75, 5.92, 13.08],
    ["№ 71273405", "Карасс: Мастер, СПБ, СГТ, 3... Таргет. Редактирова... Статистика", "одобрено несценные расходы минатора на конверсия", "Поиск и РСЯ", 1352.00, 10, 100.00, 10.13, 4829, 108, 3.27, 6.33, 21.57]
]

# Создаем DataFrame
columns = ["№ кампании", "Название", "Статус", "Места", "Расход с НДС, ₽", "Конверс...", "СРА, ₽", "СРС, ₽", "Показы", "Клики", "СТR, %", "Конверсия...", "Отказы, %"]

df1 = pd.DataFrame(data1, columns=columns)
df2 = pd.DataFrame(data2, columns=columns)

# Объединяем данные
df_combined = pd.concat([df1, df2], ignore_index=True)

# Добавляем итоговую строку
total_row = {
    "№ кампании": "ИТОГО",
    "Название": "",
    "Статус": "",
    "Места": "",
    "Расход с НДС, ₽": df_combined["Расход с НДС, ₽"].sum(),
    "Конверс...": df_combined["Конверс..."].sum(),
    "СРА, ₽": df_combined["СРА, ₽"].mean(),
    "СРС, ₽": df_combined["СРС, ₽"].mean(),
    "Показы": df_combined["Показы"].sum(),
    "Клики": df_combined["Клики"].sum(),
    "СТR, %": df_combined["СТR, %"].mean(),
    "Конверсия...": df_combined["Конверсия..."].mean(),
    "Отказы, %": df_combined["Отказы, %"].mean()
}

df_with_total = pd.concat([df_combined, pd.DataFrame([total_row])], ignore_index=True)

# Создаем Excel файл
wb = Workbook()
ws = wb.active
ws.title = "Сводная таблица кампаний"

# Заголовок
ws.merge_cells('A1:M1')
ws['A1'] = "Сводная таблица рекламных кампаний (15.06.2026 - 21.06.2026)"
ws['A1'].font = Font(size=14, bold=True)
ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
ws['A1'].fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
ws['A1'].font = Font(size=14, bold=True, color="FFFFFF")
ws.row_dimensions[1].height = 30

# Записываем данные
for r_idx, row in enumerate(dataframe_to_rows(df_with_total, index=False, header=True), 2):
    for c_idx, value in enumerate(row, 1):
        cell = ws.cell(row=r_idx, column=c_idx, value=value)
        
        # Форматирование заголовка таблицы
        if r_idx == 2:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        
        # Форматирование итоговой строки
        elif r_idx == len(df_with_total) + 2:
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        
        # Выравнивание
        if c_idx >= 5:  # Числовые колонки
            cell.alignment = Alignment(horizontal='right', vertical='center')
        else:
            cell.alignment = Alignment(horizontal='left', vertical='center')
        
        # Форматирование чисел
        if c_idx in [5, 7, 8]:  # Расход, СРА, СРС
            cell.number_format = '#,##0.00 ₽'
        elif c_idx in [6, 9, 10]:  # Конверсии, Показы, Клики
            cell.number_format = '#,##0'
        elif c_idx in [11, 12, 13]:  # CTR, Конверсия, Отказы
            cell.number_format = '0.00'
        
        # Границы
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        cell.border = thin_border

# Настройка ширины столбцов
ws.column_dimensions['A'].width = 20
ws.column_dimensions['B'].width = 40
ws.column_dimensions['C'].width = 35
ws.column_dimensions['D'].width = 15
ws.column_dimensions['E'].width = 18
ws.column_dimensions['F'].width = 12
ws.column_dimensions['G'].width = 12
ws.column_dimensions['H'].width = 12
ws.column_dimensions['I'].width = 12
ws.column_dimensions['J'].width = 12
ws.column_dimensions['K'].width = 12
ws.column_dimensions['L'].width = 12
ws.column_dimensions['M'].width = 12

ws.row_dimensions[2].height = 40

# Сохраняем файл
wb.save('Сводная_таблица_кампаний.xlsx')
print("✓ Файл 'Сводная_таблица_кампаний.xlsx' успешно создан!")
print(f"\nВсего кампаний: {len(df_combined)}")
print(f"Общий расход: {df_combined['Расход с НДС, ₽'].sum():,.2f} ₽")
print(f"Всего конверсий: {df_combined['Конверс...'].sum()}")
print(f"Всего кликов: {df_combined['Клики'].sum()}")
