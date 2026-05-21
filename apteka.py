import pandas as pd
import glob
import numpy as np
import os
from datetime import datetime
import openpyxl

# читаем csv файлы
files = glob.glob('Входящие/*.csv')
dfs = []

for file_name in files:
    small_df = pd.read_csv(file_name, encoding='cp1251', sep=';')
    dfs.append(small_df)

result_df = pd.concat(dfs, ignore_index=True)

result_df.columns = result_df.columns.str.replace(' ', '_').str.replace('.', ' ')
result_df.rename(columns={'ИНН/КПП.1': 'ИНН/КПП', 'НДС 1': 'НДС'}, inplace=True)

# читаем csv файлы
files_apteka = glob.glob('Аптеки/csv/correct/*.csv')

dfs_apteka = []

for file_name in files_apteka:
    small_df = pd.read_csv(file_name, encoding='cp1251', sep=';')
    dfs_apteka.append(small_df)

pandas = pd.concat(dfs_apteka, ignore_index=True)

# добавляем новые столбцы
pandas['Номер счет-фактуры'] = ''
pandas['Сумма счет-фактуры'] = ''
pandas['Дата счет-фактуры'] = ''
pandas['Сравнение дат'] = ''

# измнение номера для ЕАПТЕКА
pandas['Номер накладной'] = np.where(
    pandas['Поставщик'] == 'ЕАПТЕКА ООО',
    pandas['Номер накладной'].astype(str) + '/15',
    pandas['Номер накладной']
)

# фильтруем по типу документа
sbis_filtered = result_df[result_df['Тип_документа'].isin(["СчФктр", "УпдДоп", "УпдСчфДоп", "ЭДОНакл"])]

# ищем совпадение для каждой строки
for idx, row in pandas.iterrows():
    # Ищем по номеру накладной
    matches = sbis_filtered[sbis_filtered['Номер'] == row['Номер накладной']]

    if len(matches) > 0:
        first_match = matches.iloc[0]

        # Заполняем столбцы
        pandas.at[idx, 'Номер счет-фактуры'] = first_match['Номер']
        pandas.at[idx, 'Сумма счет-фактуры'] = first_match['Сумма']

        # Форматируем дату
        try:
            date_val = pd.to_datetime(first_match['Дата'])
            pandas.at[idx, 'Дата счет-фактуры'] = date_val.strftime('%d.%m.%Y')
        except:
            pandas.at[idx, 'Дата счет-фактуры'] = ''

        # Сравниваем даты
        try:
            apteka_date = pd.to_datetime(row['Дата накладной'])
            if pd.notna(date_val) and apteka_date.date() != date_val.date():
                pandas.at[idx, 'Сравнение дат'] = 'Не совпадает!'
            elif pd.isna(date_val) and pd.notna(apteka_date):
                pandas.at[idx, 'Сравнение дат'] = 'Не совпадает!'
            else:
                pandas.at[idx, 'Сравнение дат'] = ''
        except:
            pandas.at[idx, 'Сравнение дат'] = ''

final_columns = [
    '№ п/п',
    'Штрих-код партии',
    'Наименование товара',
    'Поставщик',
    'Дата приходного документа',
    'Номер приходного документа',
    'Дата накладной',
    'Номер накладной',
    'Номер счет-фактуры',
    'Сумма счет-фактуры',
    'Кол-во',
    'Сумма в закупочных ценах без НДС',
    'Ставка НДС поставщика',
    'Сумма НДС',
    'Сумма в закупочных ценах с НДС',
    'Дата счет-фактуры',
    'Сравнение дат'
]

# Проверяем наличие всех столбцов, если нет - создаем пустые
for col in final_columns:
    if col not in pandas.columns:
        pandas[col] = ''

# Выбираем только нужные столбцы в правильном порядке
final_df = pandas[final_columns]

# сохраняем в папку результат
output_dir = 'Результат'
os.makedirs(output_dir, exist_ok=True)

# Получаем сегодняшнюю дату для имени файла
today_date = datetime.now().strftime('%d-%m-%Y')

# Сохраняем в один общий файл excel
output_file = os.path.join(output_dir, f'Результат_обработки_{today_date}.xlsx')
final_df.to_excel(output_file, index=False)

print(f"Готово! Обработано строк: {len(final_df)}")
print(f"Файл сохранен: {output_file}")
