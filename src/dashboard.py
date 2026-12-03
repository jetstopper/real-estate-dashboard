import pandas as pd
import xlsxwriter
from datetime import datetime, timedelta
from pathlib import Path

# ============================================
# 1. ПУТИ
# ============================================
BASE_DIR = Path(__file__).parent.parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(exist_ok=True)

# ============================================
# 2. ИНТЕРАКТИВНЫЙ ОПРОС (БЕЗ ПОДСКАЗОК В [])
# ============================================
def ask_float(prompt, default=0):
    """Спрашивает число. Enter = default."""
    while True:
        value = input(f"{prompt}: ").strip().replace(',', '.')
        if value == '':
            return float(default)
        try:
            return float(value)
        except ValueError:
            print("   ⚠️ Введите число (например, 50000)")

def ask_int(prompt, default=0):
    while True:
        value = input(f"{prompt}: ").strip()
        if value == '':
            return int(default)
        try:
            return int(value)
        except ValueError:
            print("   ⚠️ Введите целое число")

def ask_string(prompt, default=''):
    value = input(f"{prompt}: ").strip()
    return value if value else default

print("\n" + "="*70)
print("🏠 ПЕРСОНАЛЬНЫЙ ПОДБОР КВАРТИРЫ")
print("="*70)
print("Ответьте на вопросы (или нажмите Enter для значений по умолчанию)\n")

# Основные данные
name = ask_string("Ваше имя", "Алексей")
age = ask_int("Возраст", 23)
city = ask_string("Город", "Иркутск")

# Доходы
print("\n--- 💰 ДОХОДЫ (в месяц, ₽) ---")
main_salary = ask_float("Основная зарплата", 0)
extra_income = ask_float("Дополнительный доход", 15000)
total_income = main_salary + extra_income

# Расходы
print("\n--- 💸 РАСХОДЫ (в месяц, ₽) ---")
rent = ask_float("Аренда / коммунальные услуги", 0)
food = ask_float("Еда", 15000)
transport = ask_float("Транспорт", 3000)
internet = ask_float("Связь и интернет", 1000)
entertainment = ask_float("Развлечения", 5000)
sport = ask_float("Спорт (зал, секции)", 5500)
other = ask_float("Прочие расходы", 3000)
total_expenses = rent + food + transport + internet + entertainment + sport + other

# Ипотека
print("\n--- 🏦 ИПОТЕКА ---")
down_payment = ask_float("Первоначальный взнос (₽)", 1500000)
max_monthly = ask_float("Максимальный платёж по ипотеке в месяц (₽)", 25000)
ipoteka_rate = ask_float("Процентная ставка (% годовых)", 17)
ipoteka_years = ask_int("Срок ипотеки (лет)", 20)

# Активы
print("\n--- 💎 АКТИВЫ (для информации) ---")
current_apt = ask_float("Стоимость текущей квартиры (₽)", 6500000)
car = ask_float("Стоимость автомобиля (₽)", 2500000)

print("\n" + "="*70)
print(f"✅ Данные приняты! Рассчитываем бюджет для {name}...")
print("="*70 + "\n")

# ============================================
# 3. РАСЧЁТ БЮДЖЕТА
# ============================================
free_money = total_income - total_expenses
monthly_rate = ipoteka_rate / 100 / 12
months = ipoteka_years * 12

if monthly_rate > 0:
    max_mortgage = max_monthly * ((1 + monthly_rate)**months - 1) / (monthly_rate * (1 + monthly_rate)**months)
else:
    max_mortgage = max_monthly * months

max_apartment_price = down_payment + max_mortgage
cash_after_sale = current_apt - down_payment if current_apt > 0 else 0

print(f"💰 Свободных денег в месяц: {free_money:,.0f} ₽")
print(f"🏦 Макс. сумма ипотеки: {max_mortgage:,.0f} ₽")
print(f"🏠 Макс. цена квартиры: {max_apartment_price:,.0f} ₽")
print(f"💵 Останется на руках после продажи: {cash_after_sale:,.0f} ₽\n")

# ============================================
# 4. ЗАГРУЗКА И ОЧИСТКА ДАННЫХ
# ============================================
df = pd.read_csv(DATA_DIR / 'clean_apartments.csv', encoding='utf-8-sig')
df.columns = [col.strip().lstrip('\ufeff') for col in df.columns]
df = df[df['Цена'] <= 15_000_000]
df_clean = df[df['Площадь'].notna()].copy()

print(f"[+] Квартир в анализе: {len(df_clean)}")

# ============================================
# 5. ПЕРСОНАЛЬНЫЕ КОЛОНКИ
# ============================================
def calc_monthly_payment(price, down, rate, years):
    loan = price - down
    if loan <= 0:
        return 0
    r = rate / 100 / 12
    n = years * 12
    return loan * (r * (1 + r)**n) / ((1 + r)**n - 1)

df_clean['Доступно'] = df_clean['Цена'] <= max_apartment_price
df_clean['Платеж'] = df_clean['Цена'].apply(
    lambda x: calc_monthly_payment(x, down_payment, ipoteka_rate, ipoteka_years)
)

df_clean['Рейтинг'] = 0
if 'Выгодная' in df_clean.columns:
    df_clean.loc[df_clean['Выгодная'], 'Рейтинг'] += 2
df_clean.loc[df_clean['Доступно'], 'Рейтинг'] += 1
df_clean.loc[df_clean['Платеж'] <= max_monthly, 'Рейтинг'] += 1

df_clean = df_clean.sort_values(by=['Рейтинг', 'Цена_за_м2'], ascending=[False, True])

# ============================================
# 6. СОЗДАНИЕ EXCEL
# ============================================
filename = OUTPUT_DIR / f'Дашборд_{name}_{datetime.now().strftime("%Y%m%d")}.xlsx'
workbook = xlsxwriter.Workbook(str(filename), {'nan_inf_to_errors': True})

header_fmt = workbook.add_format({'bold': True, 'bg_color': '#4472C4', 'font_color': 'white', 'border': 1, 'align': 'center', 'text_wrap': True})
title_fmt = workbook.add_format({'bold': True, 'font_size': 18, 'font_color': '#4472C4'})
subtitle_fmt = workbook.add_format({'bold': True, 'font_size': 14, 'font_color': '#4472C4'})
money_fmt = workbook.add_format({'num_format': '#,##0 ₽'})
number_fmt = workbook.add_format({'num_format': '#,##0.0'})
link_fmt = workbook.add_format({'font_color': '#0563C1', 'underline': 1})
green_fmt = workbook.add_format({'bg_color': '#C6EFCE', 'font_color': '#006100', 'border': 1, 'align': 'center'})
red_fmt = workbook.add_format({'bg_color': '#FFC7CE', 'font_color': '#9C0006', 'border': 1, 'align': 'center'})
bold_fmt = workbook.add_format({'bold': True})
italic_fmt = workbook.add_format({'italic': True})

# === ЛИСТ 1: РЫНОК КВАРТИР ===
ws1 = workbook.add_worksheet('Рынок квартир')
ws1.merge_range('A1:K1', f'🏠 Подбор квартиры для {name} ({city})', title_fmt)
ws1.write(1, 0, f'Возраст: {age} | {datetime.now().strftime("%d.%m.%Y")}', italic_fmt)

# Блок бюджета
ws1.write(3, 0, '💰 ВАШ БЮДЖЕТ:', subtitle_fmt)
budget = [
    ('Доход в месяц:', total_income),
    ('Расходы в месяц:', total_expenses),
    ('Свободных денег:', free_money),
    ('Первоначальный взнос:', down_payment),
    ('Макс. платёж по ипотеке:', max_monthly),
    ('Ставка / срок:', f'{ipoteka_rate}% / {ipoteka_years} лет'),
    ('Макс. сумма ипотеки:', max_mortgage),
    ('Макс. цена квартиры:', max_apartment_price),
]
for idx, (l, v) in enumerate(budget):
    ws1.write(4 + idx, 1, l, bold_fmt)
    if isinstance(v, (int, float)) and v > 1000:
        ws1.write(4 + idx, 2, v, money_fmt)
    else:
        ws1.write(4 + idx, 2, str(v))

# Таблица
headers = ['Описание', 'Цена', 'Площадь', 'Этаж', 'Комн.', 'Цена/м²', 'Платеж/мес', 'Доступно', 'Выгодно', 'Рейтинг', 'Ссылка']
for col, h in enumerate(headers):
    ws1.write(13, col, h, header_fmt)

row = 14
for _, apt in df_clean.iterrows():
    desc = str(apt.get('Описание', apt['Название']))[:50].replace('\n', ' ')
    ws1.write(row, 0, desc)
    ws1.write(row, 1, apt['Цена'], money_fmt)
    ws1.write(row, 2, apt['Площадь'], number_fmt)
    floor = f"{int(apt['Этаж'])}/{int(apt['Этажей_всего'])}" if pd.notna(apt['Этаж']) else "N/A"
    ws1.write(row, 3, floor)
    ws1.write(row, 4, int(apt['Комнаты']) if pd.notna(apt['Комнаты']) else 'N/A')
    ws1.write(row, 5, apt['Цена_за_м2'], money_fmt)
    ws1.write(row, 6, apt['Платеж'], money_fmt)
    
    is_avail = apt.get('Доступно', False)
    ws1.write(row, 7, '✅ Да' if is_avail else '❌ Нет', green_fmt if is_avail else red_fmt)
    
    is_good = apt.get('Выгодная', False)
    ws1.write(row, 8, '✅ Да' if is_good else '❌ Нет', green_fmt if is_good else red_fmt)
    
    rating = int(apt.get('Рейтинг', 0))
    ws1.write(row, 9, '⭐' * rating)
    
    ws1.write_url(row, 10, apt['Ссылка'], link_fmt, string='Открыть')
    row += 1

ws1.set_column('A:A', 45); ws1.set_column('B:C', 14)
ws1.set_column('D:E', 8); ws1.set_column('F:G', 14)
ws1.set_column('H:I', 10); ws1.set_column('J:J', 10); ws1.set_column('K:K', 12)
ws1.freeze_panes(14, 0)

# Диаграммы
ws_data = workbook.add_worksheet('Данные диаграмм')

chart1 = workbook.add_chart({'type': 'column'})
rooms_stats = df_clean.groupby('Комнаты').agg({'Цена': 'mean'}).reset_index()
ws_data.write(0, 0, 'Комнаты'); ws_data.write(0, 1, 'Средняя цена')
for idx, r in rooms_stats.iterrows():
    ws_data.write(idx + 1, 0, int(r['Комнаты']) if pd.notna(r['Комнаты']) else 0)
    ws_data.write(idx + 1, 1, r['Цена'])
chart1.add_series({'name': 'Цена', 'categories': ['Данные диаграмм', 1, 0, len(rooms_stats), 0],
    'values': ['Данные диаграмм', 1, 1, len(rooms_stats), 1], 'fill': {'color': '#4472C4'}})
chart1.set_title({'name': 'Средняя цена по комнатам'})
chart1.set_size({'width': 600, 'height': 350})
ws1.insert_chart('M14', chart1)

chart2 = workbook.add_chart({'type': 'scatter'})
scatter = df_clean[df_clean['Площадь'].notna()].copy()
ws_data.write(0, 4, 'Площадь'); ws_data.write(0, 5, 'Цена')
for idx, (_, apt) in enumerate(scatter.iterrows()):
    ws_data.write(idx + 1, 4, apt['Площадь']); ws_data.write(idx + 1, 5, apt['Цена'])
chart2.add_series({'name': 'Квартиры', 'categories': ['Данные диаграмм', 1, 4, len(scatter), 4],
    'values': ['Данные диаграмм', 1, 5, len(scatter), 5], 'marker': {'type': 'circle', 'size': 7, 'fill': {'color': '#ED7D31'}}})
chart2.set_title({'name': 'Цена vs Площадь'})
chart2.set_size({'width': 600, 'height': 350})
ws1.insert_chart('M32', chart2)



workbook.close()
print(f"\n[+] ✅ Дашборд создан: {filename}")
print(f"[+] Открой файл и посмотри свой персональный подбор!")