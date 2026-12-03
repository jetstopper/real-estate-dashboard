import tkinter as tk
from tkinter import ttk, messagebox
import pandas as pd
import xlsxwriter
from datetime import datetime, timedelta
from pathlib import Path
import threading
import webbrowser


BASE_DIR = Path(__file__).parent.parent
DATA_DIR = BASE_DIR / "data"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_DIR.mkdir(exist_ok=True)


class ApartmentFinderApp:
    def __init__(self, root):
        self.root = root
        self.root.title("🏠 Персональный подбор квартиры")
        self.root.geometry("700x750")
        self.root.resizable(False, False)
        
        
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('Title.TLabel', font=('Arial', 16, 'bold'), foreground='#4472C4')
        style.configure('Section.TLabel', font=('Arial', 11, 'bold'))
        
        
        title_label = ttk.Label(root, text="🏠 Персональный подбор квартиры", style='Title.TLabel')
        title_label.pack(pady=15)
        
        
        canvas = tk.Canvas(root)
        scrollbar = ttk.Scrollbar(root, orient="vertical", command=canvas.yview)
        scrollable_frame = ttk.Frame(canvas)
        
        scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        
        
        self.entries = {}
        
        
        self.create_section(scrollable_frame, "🔗 Ссылка на поиск ЦИАН")
        self.add_entry(scrollable_frame, "cian_url", "Ссылка:", placeholder="Вставь ссылку с ЦИАН...")
        
        
        self.create_section(scrollable_frame, "👤 Основные данные")
        self.add_entry(scrollable_frame, "name", "Имя:")
        self.add_entry(scrollable_frame, "age", "Возраст:", is_int=True)
        self.add_entry(scrollable_frame, "city", "Город:")
        
        
        self.create_section(scrollable_frame, "💰 Доходы (в месяц, ₽)")
        self.add_entry(scrollable_frame, "main_salary", "Основная зарплата:")
        self.add_entry(scrollable_frame, "extra_income", "Дополнительный доход:")
        
        
        self.create_section(scrollable_frame, "💸 Расходы (в месяц, ₽)")
        self.add_entry(scrollable_frame, "rent", "Аренда/ЖКХ:")
        self.add_entry(scrollable_frame, "food", "Еда:")
        self.add_entry(scrollable_frame, "transport", "Транспорт:")
        self.add_entry(scrollable_frame, "internet", "Связь/интернет:")
        self.add_entry(scrollable_frame, "entertainment", "Развлечения:")
        self.add_entry(scrollable_frame, "sport", "Спорт:")
        self.add_entry(scrollable_frame, "other", "Прочее:")
        
        
        self.create_section(scrollable_frame, "🏦 Ипотека")
        self.add_entry(scrollable_frame, "down_payment", "Первоначальный взнос (₽):")
        self.add_entry(scrollable_frame, "max_monthly", "Макс. платёж/мес (₽):")
        self.add_entry(scrollable_frame, "ipoteka_rate", "Ставка (% годовых):")
        self.add_entry(scrollable_frame, "ipoteka_years", "Срок (лет):", is_int=True)
        
       
        self.create_section(scrollable_frame, "💎 Активы (необязательно)")
        self.add_entry(scrollable_frame, "current_apt", "Текущая квартира (₽):")
        self.add_entry(scrollable_frame, "car", "Автомобиль (₽):")
        
        
        self.run_button = ttk.Button(root, text="🚀 Создать дашборд", command=self.run_analysis)
        self.run_button.pack(pady=20, ipadx=20, ipady=10)
        
        
        self.status_label = ttk.Label(root, text="", font=('Arial', 10))
        self.status_label.pack(pady=5)
    
    def create_section(self, parent, title):
        label = ttk.Label(parent, text=title, style='Section.TLabel')
        label.pack(anchor='w', padx=20, pady=(15, 5))
        ttk.Separator(parent, orient='horizontal').pack(fill='x', padx=20)
    
    def add_entry(self, parent, key, label_text, placeholder="", is_int=False):
        frame = ttk.Frame(parent)
        frame.pack(fill='x', padx=20, pady=3)
        
        label = ttk.Label(frame, text=label_text, width=30, anchor='w')
        label.pack(side='left')
        
        entry = ttk.Entry(frame, width=25)
        if placeholder:
            entry.insert(0, placeholder)
            entry.bind('<FocusIn>', lambda e: self._clear_placeholder(entry, placeholder))
            entry.bind('<FocusOut>', lambda e: self._restore_placeholder(entry, placeholder))
        entry.pack(side='right', padx=5)
        
        self.entries[key] = {'widget': entry, 'is_int': is_int, 'placeholder': placeholder}
    
    def _clear_placeholder(self, entry, placeholder):
        if entry.get() == placeholder:
            entry.delete(0, tk.END)
            entry.configure(foreground='black')
    
    def _restore_placeholder(self, entry, placeholder):
        if entry.get() == '':
            entry.insert(0, placeholder)
            entry.configure(foreground='grey')
    
    def get_value(self, key, fallback=0):
        """Получает значение. Если пусто — возвращает fallback."""
        entry_data = self.entries[key]
        value = entry_data['widget'].get().strip().replace(',', '.')
        
        # Если там placeholder — считаем пустым
        if value == '' or value == entry_data['placeholder']:
            return float(fallback) if not entry_data['is_int'] else int(fallback)
        
        try:
            if entry_data['is_int']:
                return int(float(value))
            else:
                return float(value)
        except ValueError:
            return float(fallback) if not entry_data['is_int'] else int(fallback)
    
    def run_analysis(self):
        self.run_button.config(state='disabled')
        self.status_label.config(text="⏳ Обработка...", foreground='blue')
        
        thread = threading.Thread(target=self._do_analysis)
        thread.daemon = True
        thread.start()
    
    def _do_analysis(self):
        try:
            cian_url = self.entries['cian_url']['widget'].get().strip()
            if not cian_url or cian_url == self.entries['cian_url']['placeholder']:
                self.root.after(0, lambda: messagebox.showwarning("Внимание", "Вставь ссылку с ЦИАН!"))
                self.root.after(0, self._reset_button)
                return
            
            # Получаем данные (пустые поля = 0)
            name = self.entries['name']['widget'].get().strip() or "Пользователь"
            age = self.get_value('age', 0)
            city = self.entries['city']['widget'].get().strip() or "Город"
            
            main_salary = self.get_value('main_salary')
            extra_income = self.get_value('extra_income')
            total_income = main_salary + extra_income
            
            rent = self.get_value('rent')
            food = self.get_value('food')
            transport = self.get_value('transport')
            internet = self.get_value('internet')
            entertainment = self.get_value('entertainment')
            sport = self.get_value('sport')
            other = self.get_value('other')
            total_expenses = rent + food + transport + internet + entertainment + sport + other
            
            down_payment = self.get_value('down_payment')
            max_monthly = self.get_value('max_monthly')
            ipoteka_rate = self.get_value('ipoteka_rate', 17)  
            ipoteka_years = self.get_value('ipoteka_years', 20)  
            
            
            if ipoteka_rate <= 0:
                ipoteka_rate = 17
            if ipoteka_years <= 0:
                ipoteka_years = 20
            if max_monthly <= 0:
                self.root.after(0, lambda: messagebox.showwarning("Внимание", "Укажи максимальный платёж по ипотеке!"))
                self.root.after(0, self._reset_button)
                return
            
            current_apt = self.get_value('current_apt')
            car = self.get_value('car')
            
            
            free_money = total_income - total_expenses
            monthly_rate = ipoteka_rate / 100 / 12
            months = ipoteka_years * 12
            
            if monthly_rate > 0:
                max_mortgage = max_monthly * ((1 + monthly_rate)**months - 1) / (monthly_rate * (1 + monthly_rate)**months)
            else:
                max_mortgage = max_monthly * months
            
            max_apartment_price = down_payment + max_mortgage
            
           
            csv_path = DATA_DIR / 'clean_apartments.csv'
            if not csv_path.exists():
                self.root.after(0, lambda: messagebox.showerror("Ошибка", 
                    "Файл clean_apartments.csv не найден!\nСначала запусти парсер и аналитику."))
                self.root.after(0, self._reset_button)
                return
            
            df = pd.read_csv(csv_path, encoding='utf-8-sig')
            df.columns = [col.strip().lstrip('\ufeff') for col in df.columns]
            df = df[df['Цена'] <= 15_000_000]
            df_clean = df[df['Площадь'].notna()].copy()
            
            if len(df_clean) == 0:
                self.root.after(0, lambda: messagebox.showerror("Ошибка", 
                    "Нет данных о квартирах. Запусти парсер ЦИАН."))
                self.root.after(0, self._reset_button)
                return
            
            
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
            
            
            filename = OUTPUT_DIR / f'Дашборд_{name}_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx'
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
            
            
            ws1 = workbook.add_worksheet('Рынок квартир')
            ws1.merge_range('A1:K1', f'🏠 Подбор квартиры для {name} ({city})', title_fmt)
            ws1.write(1, 0, f'Возраст: {age} | {datetime.now().strftime("%d.%m.%Y")}', italic_fmt)
            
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
            
            self.root.after(0, lambda: self._show_success(filename))
            
        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("Ошибка", f"Произошла ошибка:\n{str(e)}"))
            self.root.after(0, self._reset_button)
    
    def _show_success(self, filename):
        self.status_label.config(text="✅ Готово!", foreground='green')
        self.run_button.config(state='normal')
        
        if messagebox.askyesno("Успех!", f"Дашборд создан:\n{filename}\n\nОткрыть файл?"):
            webbrowser.open(str(filename))
    
    def _reset_button(self):
        self.run_button.config(state='normal')
        self.status_label.config(text="")


if __name__ == "__main__":
    root = tk.Tk()
    app = ApartmentFinderApp(root)
    root.mainloop()