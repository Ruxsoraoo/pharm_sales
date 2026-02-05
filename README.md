import pandas as pd
df = pd.read_excel('D:/8.Data analysis/Курс основы базы данных/Проект/Базы данных/Pharma_data_analysis.xlsx', 
                   sheet_name='Pharma_data')
df.head()
df.info()
# Переименование столбцов под naming convention
df.columns = df.columns.str.lower()
df = df.rename(columns={
    'customer name': 'customer_name',
    'product name' : 'product_name',
    'product class' : 'product_class',
    'name of sales rep' : 'sales_rep',
    'sales team' : 'sales_team'})

# удаление дубликатов строк
df = df.drop_duplicates()

# работа с пропущенными/пустыми значениями
df.isnull()

import sqlite3
conn = sqlite3.connect('pharma.db')
df.to_sql('pharma_sales', conn, if_exists='replace', index=False)
data_dict = pd.DataFrame({
    'Column Name': df.columns,
    'Data Type': df.dtypes.values,
    'Missing Values': df.isnull().sum().values,
    'Description': [
        "Название дистрибьютора",
        "Имя клиента",
        "Город продажи",
        "Страна",
        "Широта координаты точки продажи",
        "Долгота координаты точки продажи",
        "Канал продаж",
        "Подканал продаж",
        "Название продукта",
        "Класс продукта",
        "Количество проданных единиц",
        "Цена за единицу",
        "Общая сумма продаж",
        "Месяц продажи",
        "Год продажи",
        "ФИО торгового представителя",
        "Менеджер по продажам",
        "Команда продаж"
    ],
    'Source Field': df.columns,
    'Target Field': [col.lower().replace(" ", "_") for col in df.columns]
})

import IPython
IPython.display.display(data_dict)
import sqlite3
import pandas as pd

# Подключение к SQLite-базе
conn = sqlite3.connect('pharma.db')

# Проверим, какие таблицы есть в базе
tables = pd.read_sql_query("SELECT name FROM sqlite_master WHERE type='table';", conn)
print(tables)

# Посмотрим структуру таблицы
df = pd.read_sql_query("PRAGMA table_info(pharma_sales);", conn)
print(df)
# Топ-5 менеджеров по выручке
query = """
SELECT manager, SUM(sales) AS total_sales
FROM pharma_sales
GROUP BY manager
ORDER BY total_sales DESC
LIMIT 5;
"""

top_managers = pd.read_sql_query(query, conn)
top_managers

# Топ-5 продуктов по количеству продаж
query = """
SELECT product_name, SUM(quantity) AS total_quantity
FROM pharma_sales
GROUP BY product_name
ORDER BY total_quantity DESC
LIMIT 5;
"""

top_products = pd.read_sql_query(query, conn)
top_products

# Топ-5 стран по общей выручке
query = """
SELECT country, SUM(sales) AS total_sales
FROM pharma_sales
GROUP BY country
ORDER BY total_sales DESC
LIMIT 5;
"""

top_countries = pd.read_sql_query(query, conn)
top_countries

# Приток/отток клиентов (по годам)
query = """
SELECT year, COUNT(DISTINCT customer_name) AS unique_customers
FROM pharma_sales
GROUP BY year
ORDER BY year;
"""

customers_yearly = pd.read_sql_query(query, conn)
customers_yearly

# RFM-анализ
query = """
SELECT customer_name,
       MAX(year) AS last_purchase_year,
       COUNT(*) AS frequency,
       SUM(sales) AS monetary_value
FROM pharma_sales
GROUP BY customer_name
ORDER BY monetary_value DESC
LIMIT 10;
"""

rfm = pd.read_sql_query(query, conn)
rfm

# Анализ цен по странам в динамике (по месяцам и годам)
query = """
SELECT country, year, month, AVG(price) AS avg_price
FROM pharma_sales
GROUP BY country, year, month
ORDER BY country, year, month;
"""

price_trends = pd.read_sql_query(query, conn)
price_trends

import pandas as pd

# Создаем Excel-файл с несколькими листами
with pd.ExcelWriter("pharma_analysis_results.xlsx", engine='xlsxwriter') as writer:
    top_managers.to_excel(writer, sheet_name="Top_Managers", index=False)
    top_products.to_excel(writer, sheet_name="Top_Products", index=False)
    top_countries.to_excel(writer, sheet_name="Top_Countries", index=False)
    customers_yearly.to_excel(writer, sheet_name="Customer_Flow", index=False)
    rfm.to_excel(writer, sheet_name="RFM_Analysis", index=False)
    price_trends.to_excel(writer, sheet_name="Price_Trends", index=False)

print("✅ Все таблицы успешно сохранены в pharma_analysis_results.xlsx")

