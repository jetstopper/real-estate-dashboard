import time
import random
import re
import pandas as pd
from pathlib import Path
from playwright.sync_api import sync_playwright

BASE_DIR = Path(__file__).parent.parent
DATA_DIR = BASE_DIR / "data"
PROFILE_DIR = BASE_DIR / "cian_browser_profile"

class CianParser:
    def __init__(self, search_url, max_pages=2):
        self.search_url = search_url
        self.max_pages = max_pages
        self.data = []

    def parse_page(self, page, page_num):
        print(f"\n[*] Парсим страницу {page_num}...")
        items = page.query_selector_all('article')
        print(f"[+] Найдено article-элементов: {len(items)}")

        for item in items:
            try:
                link_el = item.query_selector('a[href*="/sale/"]')
                if not link_el:
                    continue
                link = link_el.get_attribute('href')
                if not link or not any(x in link for x in ['/flat/', '/kvartira/', '/studii/', '/komnata/']):
                    continue
                if not link.startswith('https'):
                    link = 'https://www.cian.ru' + link

                
                full_text = item.inner_text().strip()

              
                price = 0
                prices_found = re.findall(r'(\d[\d\s]{5,})\s*[₽руб]', full_text)
                if prices_found:
                    price = int(''.join(filter(str.isdigit, prices_found[0])))

                if price > 1000000:
                    self.data.append({
                        'Название': full_text,   
                        'Цена': price,
                        'Ссылка': link
                    })
            except Exception:
                continue

        print(f"[+] На странице {page_num} добавлено: {len(self.data)}")

    def run(self):
        DATA_DIR.mkdir(exist_ok=True)
        with sync_playwright() as p:
            context = p.chromium.launch_persistent_context(
                user_data_dir=str(PROFILE_DIR),
                headless=False,
                args=['--disable-blink-features=AutomationControlled'],
                viewport={"width": 1920, "height": 1080},
                locale="ru-RU", timezone_id="Europe/Moscow"
            )
            page = context.pages[0] if context.pages else context.new_page()

            for i in range(1, self.max_pages + 1):
                url = f"{self.search_url}&p={i}" if i > 1 else self.search_url
                print(f"\n[*] Загружаем: {url}")
                page.goto(url, wait_until='domcontentloaded')
                time.sleep(random.uniform(3, 5))
                for _ in range(3):
                    page.evaluate("window.scrollBy(0, 800)")
                    time.sleep(1)
                self.parse_page(page, i)
                if i < self.max_pages:
                    time.sleep(random.uniform(3, 5))

            context.close()

        if self.data:
            df = pd.DataFrame(self.data)
            df.to_csv(DATA_DIR / 'raw_apartments_cian.csv', index=False, encoding='utf-8-sig')
            print(f"\n[+] Успех! Спарсили {len(self.data)} квартир.")
            print(f"[+] Проверь: в столбце 'Название' теперь полный текст карточки")
        else:
            print("\n[!] Не удалось спарсить ни одного объявления.")

if __name__ == "__main__":
    TARGET_URL = "https://irkutsk.cian.ru/cat.php?currency=2&deal_type=sale&engine_version=2&maxprice=10000000&object_type%5B0%5D=2&offer_type=flat&region=4774&room2=1&room3=1&with_newobject=1"
    parser = CianParser(search_url=TARGET_URL, max_pages=2)
    parser.run()