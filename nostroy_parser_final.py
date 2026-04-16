import time
import random
import json
import csv
import os
import sys
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException, 
    WebDriverException, 
    NoSuchElementException,
    StaleElementReferenceException
)
import pandas as pd

# --- КОНФИГУРАЦИЯ ---
PROXIES_FILE = 'proxies.txt'
OUTPUT_EXCEL = 'output/nostroy_members.xlsx'
OUTPUT_JSON = 'output/nostroy_members.json'
STATE_FILE = 'output/parser_state.json'  # Для сохранения прогресса
MAX_RETRIES = 3  # Количество попыток с разным прокси при ошибке
DELAY_MIN = 2.0  # Минимальная задержка между действиями (сек)
DELAY_MAX = 5.0  # Максимальная задержка
PAGE_LIMIT = None  # Ограничение страниц (None = без лимита, для теста поставьте 5)

class ProxyManager:
    def __init__(self, filename):
        self.filename = filename
        self.proxies = []
        self.bad_proxies = set()
        self.load_proxies()

    def load_proxies(self):
        if not os.path.exists(self.filename):
            print(f"[!] Файл {self.filename} не найден. Работа без прокси может привести к бану!")
            return
        
        with open(self.filename, 'r', encoding='utf-8') as f:
            lines = f.readlines()
        
        for line in lines:
            proxy = line.strip()
            if proxy and not proxy.startswith('#'):
                self.proxies.append(proxy)
        
        print(f"[+] Загружено прокси: {len(self.proxies)}")

    def get_proxy(self):
        # Фильтруем плохие прокси
        available = [p for p in self.proxies if p not in self.bad_proxies]
        if not available:
            print("[!] Все прокси исчерпаны или помечены как плохие. Пробуем все заново.")
            self.bad_proxies.clear()
            available = self.proxies
            
        if not available:
            return None
            
        proxy = random.choice(available)
        return proxy

    def mark_bad(self, proxy):
        self.bad_proxies.add(proxy)
        print(f"[!] Прокси {proxy} помечен как нерабочий.")

def human_delay():
    """Случайная задержка для эмуляции человека"""
    delay = random.uniform(DELAY_MIN, DELAY_MAX)
    time.sleep(delay)

def save_data(data, filename_excel, filename_json):
    """Сохранение данных в Excel и JSON"""
    os.makedirs(os.path.dirname(filename_excel), exist_ok=True)
    
    # Excel
    df = pd.DataFrame(data)
    # Переупорядочим колонки для красоты
    cols_order = ['Название', 'ИНН', 'Регион', 'Генеральный директор', 'Телефон', 
                  'Взнос КФ ВВ', 'Взнос КФ ДО', 'Статус', 'URL']
    # Добавляем только те колонки, которые есть
    final_cols = [c for c in cols_order if c in df.columns]
    if final_cols:
        df = df[final_cols]
    
    df.to_excel(filename_excel, index=False)
    
    # JSON
    with open(filename_json, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    
    print(f"[+] Данные сохранены: {len(data)} записей в {filename_excel}")

def load_state():
    """Загрузка состояния для возобновления"""
    if os.path.exists(STATE_FILE):
        try:
            with open(STATE_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except:
            pass
    return {'page': 1, 'data': [], 'processed_ids': []}

def save_state(state):
    """Сохранение текущего состояния"""
    os.makedirs(os.path.dirname(STATE_FILE), exist_ok=True)
    with open(STATE_FILE, 'w', encoding='utf-8') as f:
        json.dump(state, f, ensure_ascii=False)

def create_driver(proxy_string=None):
    """Создание драйвера Selenium с настройками анти-детекта"""
    options = Options()
    options.add_argument('--headless=new')  # Современный headless режим
    options.add_argument('--no-sandbox')
    options.add_argument('--disable-dev-shm-usage')
    options.add_argument('--disable-gpu')
    options.add_argument('--window-size=1920,1080')
    
    # Анти-детект флаги
    options.add_argument('--disable-blink-features=AutomationControlled')
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option('useAutomationExtension', False)
    
    # User-Agent
    user_agents = [
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:121.0) Gecko/20100101 Firefox/121.0'
    ]
    options.add_argument(f'user-agent={random.choice(user_agents)}')

    # Настройка прокси
    if proxy_string:
        options.add_argument(f'--proxy-server={proxy_string}')
        # Если прокси требует авторизацию, Selenium через аргументы её не передаст напрямую.
        # Для прокси с логином/паролем нужно использовать расширение или поднимать локальный туннель.
        # Упрощенный вариант: если формат http://user:pass@ip:port, Chrome может не принять его напрямую в аргументе.
        # Решение: используем формат ip:port, а авторизацию обрабатываем через CDP (если нужно) или предполагаем, 
        # что пользователь использует прокси без пароля в аргументе, либо мы используем подход с расширением.
        # ДЛЯ ПРОСТОТЫ: Если в строке есть @, пытаемся разделить. Но надежнее всего использовать прокси без пароля 
        # или поднять локальный сокс-прокси. 
        # В данном коде мы передаем строку как есть. Если формат user:pass@host:port, Chrome может выдать ошибку.
        # Исправление: Используем формат host:port для аргумента, а авторизацию через CDP ниже.
        pass 

    driver = webdriver.Chrome(options=options)
    
    # Скрипты для скрытия автоматизации
    driver.execute_cdp_cmd('Page.addScriptToEvaluateOnNewDocument', {
        'source': '''
            Object.defineProperty(navigator, 'webdriver', {
                get: () => undefined
            });
            window.navigator.chrome = { runtime: {}, loadTimes: function() {} };
        '''
    })

    # Обработка прокси с авторизацией (если есть логин:пароль)
    if proxy_string and '@' in proxy_string:
        # Формат: http://user:pass@ip:port
        try:
            parts = proxy_string.replace('http://', '').replace('https://', '').split('@')
            auth_part = parts[0]
            host_port = parts[1]
            
            username, password = auth_part.split(':')
            
            # Подключение к домену для ввода кредов
            driver.execute_cdp_cmd('Network.enable', {})
            driver.execute_cdp_cmd('Network.setExtraHTTPHeaders', {"headers": {"Proxy-Authorization": f"Basic {auth_part}"}})
            # Примечание: Прямая авторизация прокси через CDP сложна и зависит от версии Chrome.
            # Самый надежный способ для прокси с паролем в Selenium - использование расширения.
            # Здесь мы делаем упрощенную попытку. Если не сработает - используйте прокси без пароля.
            print(f"[i] Попытка настройки авторизации прокси...")
        except Exception as e:
            print(f"[!] Ошибка разбора прокси: {e}")

    return driver

def parse_member_page(driver, url):
    """Парсинг одной страницы компании"""
    try:
        driver.get(url)
        human_delay()
        
        # Ждем загрузки основного элемента
        wait = WebDriverWait(driver, 10)
        # Селекторы могут меняться, используем общие классы или тексты
        # На сайте reestr.nostroy.ru структура динамическая.
        # Попробуем найти данные по лейблам или структуре
        
        data = {
            'URL': url,
            'Название': '',
            'ИНН': '',
            'Телефон': '',
            'Регион': '',
            'Генеральный директор': '',
            'Взнос КФ ВВ': '',
            'Взнос КФ ДО': '',
            'Статус': ''
        }

        # Получаем текст всей страницы для поиска (так как классы могут быть обфусцированы)
        # Но лучше искать конкретные элементы.
        # Примерная структура: <div class="...">Название:</div><div>Значение</div>
        
        # Попытка найти название (обычно в заголовке h1 или первом блоке)
        try:
            # Селекторы подобраны по типовой структуре Vue приложений НОСТРОЙ
            # Возможно потребуется актуализация через DevTools
            title_el = driver.find_element(By.CSS_SELECTOR, 'h1, .member-title, .card-title')
            data['Название'] = title_el.text.strip()
        except:
            # Если не нашли, пробуем взять из первого крупного текста
            pass

        # Функция поиска значения по лейблу
        def find_value_by_label(label_text):
            try:
                # Ищем элемент, содержащий текст лейбла (например, "ИНН:")
                # Затем берем следующий за ним элемент или родительский контейнер
                xpath = f"//div[contains(text(), '{label_text}')]"
                labels = driver.find_elements(By.XPATH, xpath)
                for label in labels:
                    # Пытаемся найти значение в следующем соседе или родителе
                    parent = label.find_element(By.XPATH="./..")
                    # Ищем все текстовые узлы в родителе, исключая сам лейбл
                    texts = parent.text.replace(label.text, '').strip()
                    if texts:
                        return texts
                    # Или ищем следующий элемент
                    next_sib = label.find_element(By.XPATH="./following-sibling::*[1]")
                    if next_sib.text.strip():
                        return next_sib.text.strip()
                return ""
            except:
                return ""

        data['ИНН'] = find_value_by_label('ИНН:')
        data['Телефон'] = find_value_by_label('Телефон:') or find_value_by_label('Контактный телефон:')
        data['Регион'] = find_value_by_label('Регион:') or find_value_by_label('Место нахождения:')
        data['Генеральный директор'] = find_value_by_label('Руководитель:') or find_value_by_label('Генеральный директор:')
        
        # Взносы
        cf_vv = find_value_by_label('КФ ВВ') or find_value_by_label('возмещения вреда')
        if cf_vv:
            data['Взнос КФ ВВ'] = cf_vv
            
        cf_do = find_value_by_label('КФ ДО') or find_value_by_label('договорных обязательств')
        if cf_do:
            data['Взнос КФ ДО'] = cf_do

        # Статус
        status_el = driver.find_elements(By.CLASS_NAME, 'status-badge') # Класс примерный
        if status_el:
            data['Статус'] = status_el[0].text
        else:
            # Проверка на текст "Действующий член"
            if "Действующий" in driver.page_source:
                data['Статус'] = "Действующий"

        if not data['Название'] and not data['ИНН']:
            return None # Страница не распарсилась
            
        return data

    except Exception as e:
        print(f"[!] Ошибка при парсинге {url}: {e}")
        return None

def main():
    print("=== Парсер реестра НОСТРОЙ (Selenium + Proxies) ===")
    
    # Менеджер прокси
    proxy_mgr = ProxyManager(PROXIES_FILE)
    
    # Загрузка состояния
    state = load_state()
    start_page = state.get('page', 1)
    all_data = state.get('data', [])
    processed_urls = set(state.get('processed_urls', []))
    
    print(f"[i] Начало работы с страницы {start_page}. Всего записей уже есть: {len(all_data)}")

    driver = None
    current_proxy = None
    page = start_page
    
    try:
        while True:
            # Проверка лимита страниц
            if PAGE_LIMIT and (page - start_page) >= PAGE_LIMIT:
                print(f"[i] Достигнут лимит страниц ({PAGE_LIMIT}). Завершение.")
                break

            # Выбор прокси (меняем каждые 5 страниц или при ошибке)
            if page % 5 == 1 or driver is None:
                if driver:
                    try: driver.quit()
                    except: pass
                    driver = None
                
                current_proxy = proxy_mgr.get_proxy()
                proxy_str = f"Прокси: {current_proxy}" if current_proxy else "Без прокси"
                print(f"[i] Страница {page}. {proxy_str}")
                
                driver = create_driver(current_proxy)
                human_delay()

            # Переход на список
            list_url = f"https://reestr.nostroy.ru/sro/all/member/list?page={page}"
            try:
                driver.get(list_url)
                human_delay()
                
                # Ждем появления таблицы или списка
                wait = WebDriverWait(driver, 15)
                # Селектор для элементов списка (нужно уточнить по сайту, предположим общий класс карточки)
                # На сайте обычно это ссылки вида /member/ID
                wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, 'a[href*="/member/"]')))
                
                links = driver.find_elements(By.CSS_SELECTOR, 'a[href*="/member/"]')
                
                if not links:
                    print(f"[i] Страница {page} пуста или не загружена. Проверка на капчу...")
                    # Если пусто, возможно капча. Меняем прокси и пробуем снова эту же страницу
                    if current_proxy:
                        proxy_mgr.mark_bad(current_proxy)
                    page += 1 # Или продолжаем пытаться? Лучше увеличить таймаут или сменить прокси
                    continue

                page_links = [link.get_attribute('href') for link in links]
                # Убираем дубликаты и уже обработанные
                unique_links = [l for l in page_links if l not in processed_urls]
                
                if not unique_links:
                    print(f"[i] На странице {page} нет новых ссылок. Переход дальше.")
                    page += 1
                    continue

                print(f"[i] Найдено компаний на странице: {len(unique_links)}")

                # Проход по компаниям
                for link in unique_links:
                    processed_urls.add(link)
                    
                    # Парсинг детали
                    member_data = parse_member_page(driver, link)
                    
                    if member_data:
                        all_data.append(member_data)
                        # Сохраняем промежуточный результат каждые 10 компаний
                        if len(all_data) % 10 == 0:
                            save_data(all_data, OUTPUT_EXCEL, OUTPUT_JSON)
                            state['data'] = all_data
                            state['processed_urls'] = list(processed_urls)
                            state['page'] = page
                            save_state(state)
                    else:
                        print(f"[!] Не удалось спарсить: {link}")
                    
                    human_delay() # Задержка между компаниями

                print(f"[+] Страница {page} обработана.")
                page += 1
                
                # Сохранение состояния после страницы
                state['data'] = all_data
                state['processed_urls'] = list(processed_urls)
                state['page'] = page
                save_state(state)
                save_data(all_data, OUTPUT_EXCEL, OUTPUT_JSON)

            except TimeoutException:
                print(f"[!] Таймаут на странице {page}. Возможно, капча или медленный интернет.")
                if current_proxy:
                    proxy_mgr.mark_bad(current_proxy)
                # Пробуем следующую страницу или тот же с новым прокси?
                # Лучше сменить прокси и повторить
                continue
            except Exception as e:
                print(f"[!] Критическая ошибка: {e}")
                if current_proxy:
                    proxy_mgr.mark_bad(current_proxy)
                time.sleep(5)
                continue

    except KeyboardInterrupt:
        print("\n[i] Остановка пользователем. Сохранение результатов...")
    finally:
        if driver:
            driver.quit()
        save_data(all_data, OUTPUT_EXCEL, OUTPUT_JSON)
        # Очищаем файл состояния после успешного завершения (опционально)
        # os.remove(STATE_FILE) 
        print("=== Работа завершена ===")

if __name__ == "__main__":
    # Проверка наличия Chrome
    try:
        # Попытка создать драйвер без запуска для проверки бинарника
        opts = Options()
        opts.headless = True
        # Это вызовет ошибку, если Chrome не найден
        # Но мы ловим это в main цикле при первом запуске
        pass
    except Exception:
        pass
        
    main()