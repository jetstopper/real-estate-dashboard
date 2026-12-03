import pandas as pd
import numpy as np
import re
from pathlib import Path

BASE_DIR = Path(__file__).parent.parent
DATA_DIR = BASE_DIR / "data"

df = pd.read_csv(DATA_DIR / 'raw_apartments_cian.csv', encoding='utf-8-sig')
df.columns = [col.strip().lstrip('\ufeff') for col in df.columns]
print(f"[+] Загружено сырых объявлений: {len(df)}")

df = df[(df['Цена'] >= 1500000) & (df['Цена'] <= 30000000)]
print(f"[+] После фильтрации по цене: {len(df)}")

def make_description(text):
    """Первая осмысленная строка карточки — для красивой колонки в Excel"""
    if pd.isna(text):
        return ""
    for line in str(text).split('\n'):
        line = line.strip()
        if any(w in line.lower() for w in ['комн', 'студ', 'квартира']):
            return line
    return str(text).split('\n')[0].strip()

def parse_rooms(text):
    if pd.isna(text): return None
    m = re.search(r'(\d)-комн', str(text))
    if m: return int(m.group(1))
    if 'студ' in str(text).lower(): return 0
    return None

def parse_area(text):
    if pd.isna(text): return None
    t = str(text)
    
    m = re.search(r'квартира[,\s]+([\d]+[,\.\d]*\d)', t, re.IGNORECASE)
    if m:
        try:
            return float(m.group(1).replace(',', '.'))
        except ValueError:
            pass
    
    
    m = re.search(r'(\d+[,\.\d]*\d)\s*м', t)
    if m:
        try:
            val = float(m.group(1).replace(',', '.'))
            if 15 <= val <= 300:
                return val
        except ValueError:
            pass
    
    return None

def parse_floor(text):
    if pd.isna(text): return None, None
    m = re.search(r'(\d+)\s*/\s*(\d+)\s*этаж', str(text))
    if m: return int(m.group(1)), int(m.group(2))
    return None, None

df['Описание'] = df['Название'].apply(make_description)
df['Комнаты'] = df['Название'].apply(parse_rooms)
df['Площадь'] = df['Название'].apply(parse_area)
floors = df['Название'].apply(parse_floor)
df['Этаж'] = [f[0] for f in floors]
df['Этажей_всего'] = [f[1] for f in floors]

df['Цена_за_м2'] = np.where(df['Площадь'] > 0, df['Цена'] / df['Площадь'], np.nan)
median_price_m2 = df['Цена_за_м2'].median()
print(f"\n[+] Медианная цена за м²: {median_price_m2:,.0f} ₽")

df['Выгодная'] = df['Цена_за_м2'] < (median_price_m2 * 0.9)
print(f"[+] Выгодных сделок: {df['Выгодная'].sum()}")

df = df.sort_values(by=['Выгодная', 'Цена_за_м2'], ascending=[False, True])
df = df.dropna(subset=['Цена']).reset_index(drop=True)

df.to_csv(DATA_DIR / 'clean_apartments.csv', index=False, encoding='utf-8-sig')
print(f"\n[+] Итого чистых: {len(df)}")

print("\n" + "="*80)
print("🔥 ТОП-5 ВЫГОДНЫХ СДЕЛОК:")
for idx, row in df[df['Выгодная']].head(5).iterrows():
    print(f"\n{idx+1}. {row['Описание']}")
    print(f"   💰 {row['Цена']:,.0f} ₽ | 📐 {row['Площадь']} м² | 🏢 {row['Этаж']}/{row['Этажей_всего']} | 📊 {row['Цена_за_м2']:,.0f} ₽/м²")

print("\n📊 СТАТИСТИКА:")
print(f"Всего: {len(df)} | Медиана: {df['Цена'].median():,.0f} ₽ | Ср. за м²: {df['Цена_за_м2'].mean():,.0f} ₽ | Ср. площадь: {df['Площадь'].mean():.1f} м²")