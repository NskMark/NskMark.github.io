#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Nostroy Parser (No-Browser Version)
Парсит реестр НОСТРОЙ без использования браузера, через прямые API запросы.
Требует список прокси в файле proxies.txt.
Выводит результат в Excel.
"""

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import json
import time
import random
import os
import sys
import pandas as pd
from datetime import datetime
from fake_useragent import UserAgent
import logging

# Настройка логирования
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler("parser.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout)
    ]
)
logger = logging.getLogger(__name__)

class ProxyManager:
    def __init__(self, proxy_file="proxies.txt"):
        self.proxies = []
        self.current_index = 0
        self.load_proxies(proxy_file)

    def load_proxies(self, filename):
        if not os.path.exists(filename):
            logger.error(f"Файл {filename} не найден! Создайте его со списком прокси.")
            sys.exit(1)
        
        with open(filename, 'r', encoding='utf-8') as f:
            lines = f.readlines()
        
        for line in lines:
            line = line.strip()
            if line and not line.startswith('#'):
                # Приводим к формату http://user:pass@ip:port если нужно
                if not line.startswith('http'):
                    line = f"http://{line}"
                self.proxies.append(line)
        
        if not self.proxies:
            logger.error("Список прокси пуст!")
            sys.exit(1)
            
        logger.info(f"Загружено {len(self.proxies)} прокси.")

    def get_next_proxy(self):
        if not self.proxies:
            return None
        
        proxy_url = self.proxies[self.current_index]
        self.current_index = (self.current_index + 1) % len(self.proxies)
        
        return {
            "http": proxy_url,
            "https": proxy_url
        }

class NostroyAPIClient:
    def __init__(self, proxy_manager):
        self.proxy_manager = proxy_manager
        self.session = requests.Session()
        self.ua = UserAgent()
        
        # Базовые заголовки, эмулирующие браузер
        self.base_headers = {
            "Accept": "application/json, text/plain, */*",
            "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
            "Accept-Encoding": "gzip, deflate, br",
            "Connection": "keep-alive",
            "Content-Type": "application/json",
            "Origin": "https://reestr.nostroy.ru",
            "Referer": "https://reestr.nostroy.ru/",
            "Sec-Fetch-Dest": "empty",
            "Sec-Fetch-Mode": "cors",
            "Sec-Fetch-Site": "same-origin",
        }
        
        # Настройка сессии для повторных попыток
        retries = Retry(total=3, backoff_factor=1, status_forcelist=[429, 500, 502, 503, 504])
        adapter = HTTPAdapter(max_retries=retries)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

    def _get_headers(self):
        headers = self.base_headers.copy()
        headers["User-Agent"] = self.ua.random
        # Добавляем случайный порядок заголовков для уникальности (опционально)
        return headers

    def _make_request(self, url, method="GET", data=None, params=None):
        max_retries = 5
        attempt = 0
        
        while attempt < max_retries:
            proxy = self.proxy_manager.get_next_proxy()
            headers = self._get_headers()
            
            try:
                logger.debug(f"Запрос к {url} через прокси {proxy['http'] if proxy else 'None'}")
                
                response = self.session.request(
                    method=method,
                    url=url,
                    headers=headers,
                    json=data,
                    params=params,
                    proxies=proxy,
                    timeout=30
                )
                
                if response.status_code == 403 or response.status_code == 429:
                    logger.warning(f"Блокировка или лимит (код {response.status_code}). Смена прокси...")
                    attempt += 1
                    time.sleep(random.uniform(2, 5))
                    continue
                
                response.raise_for_status()
                return response.json()
                
            except requests.exceptions.ProxyError as e:
                logger.warning(f"Ошибка прокси: {e}. Пробуем следующий...")
                attempt += 1
                time.sleep(1)
            except requests.exceptions.RequestException as e:
                logger.error(f"Ошибка запроса: {e}")
                attempt += 1
                time.sleep(random.uniform(2, 5))
            except json.JSONDecodeError:
                logger.error("Не удалось распарсить JSON ответ.")
                return None
        
        logger.error("Превышено количество попыток запроса.")
        return None

    def get_members_list(self, page=1, per_page=20):
        """Получение списка компаний со страницы реестра"""
        # Эмуляция запроса GraphQL или REST API, который использует фронтенд
        # Примечание: URL и структура тела запроса основаны на анализе сети браузера.
        # Если сайт использует GraphQL, тело запроса будет сложнее.
        # Ниже приведен пример для стандартного REST API пагинации.
        
        url = "https://reestr.nostroy.ru/api/v1/reestr/member/list" # Примерный URL, может потребоваться уточнение через DevTools
        
        # Тело запроса, типичное для таких реестров (фильтры)
        payload = {
            "filter": {
                "status": "ACTIVE", # Только действующие
                "type": "SRO_MEMBER"
            },
            "pagination": {
                "page": page,
                "limit": per_page
            }
        }
        
        # ВАЖНО: Так как я не могу видеть актуальный трафик в реальном времени,
        # этот метод может потребовать корректировки URL или структуры payload,
        # если сайт использует специфический GraphQL эндпоинт.
        # Попытка эмулировать стандартный запрос.
        
        return self._make_request(url, method="POST", data=payload)

    def get_member_details(self, member_id):
        """Получение детальной информации о компании по ID"""
        url = f"https://reestr.nostroy.ru/api/v1/reestr/member/{member_id}"
        return self._make_request(url, method="GET")

class NostroyParser:
    def __init__(self, proxy_file="proxies.txt", output_file="sro_members.xlsx"):
        self.proxy_manager = ProxyManager(proxy_file)
        self.client = NostroyAPIClient(self.proxy_manager)
        self.output_file = output_file
        self.results = []
        self.processed_ids = set()

    def parse_member_details(self, member_id):
        """Парсинг деталей одной компании"""
        if member_id in self.processed_ids:
            return None
            
        logger.info(f"Парсинг компании ID: {member_id}")
        data = self.client.get_member_details(member_id)
        
        if not data:
            return None
            
        # Извлечение данных (структура зависит от ответа API)
        # Здесь мы предполагаем структуру ответа. В реальности нужно адаптировать под ключи JSON.
        info = data.get('data', {}) or data # Иногда данные лежат в ключе 'data'
        
        row = {
            "ID": member_id,
            "Название": info.get('fullName') or info.get('name', ''),
            "ИНН": info.get('inn', ''),
            "Телефон": info.get('phone', '') or info.get('contactPhone', ''),
            "Регион": info.get('regionName') or info.get('region', ''),
            "Директор": info.get('directorName') or info.get('ceo', ''),
            "Статус": info.get('statusName', 'UNKNOWN'),
            "Взнос КФ ВВ": info.get('compensationFundHarmAmount', '-'),
            "Взнос КФ ОДО": info.get('compensationFundContractAmount', '-'),
            "Дата обновления": datetime.now().strftime("%Y-%m-%d %H:%M")
        }
        
        self.processed_ids.add(member_id)
        return row

    def save_to_excel(self):
        if not self.results:
            logger.warning("Нет данных для сохранения.")
            return
            
        df = pd.DataFrame(self.results)
        
        # Переупорядочивание колонок для удобства
        columns_order = [
            "Название", "ИНН", "Регион", "Директор", "Телефон", 
            "Взнос КФ ВВ", "Взнос КФ ОДО", "Статус", "ID", "Дата обновления"
        ]
        # Оставляем только те колонки, которые есть в DF
        final_columns = [c for c in columns_order if c in df.columns]
        df = df[final_columns]
        
        try:
            df.to_excel(self.output_file, index=False, engine='openpyxl')
            logger.info(f"Данные успешно сохранены в {self.output_file}")
        except Exception as e:
            logger.error(f"Ошибка при сохранении Excel: {e}")
            # Фолбэк на CSV если Excel не работает
            csv_file = self.output_file.replace('.xlsx', '.csv')
            df.to_csv(csv_file, index=False, sep=';', encoding='utf-8-sig')
            logger.info(f"Сохранено в CSV: {csv_file}")

    def run(self, max_pages=100, test_mode=False):
        logger.info("Запуск парсера (режим без браузера)...")
        
        # ТАК КАК МЫ НЕ МОЖЕМ УГАДАТЬ ТОЧНЫЙ API БЕЗ БРАУЗЕРА В РЕАЛЬНОМ ВРЕМЕНИ,
        # МЫ ИСПОЛЬЗУЕМ ПОДХОД "ПЕРЕБОР ID", ЕСЛИ СПИСОК ID ИЗВЕСТЕН,
        # ИЛИ ПЫТАЕМСЯ ОБРАТИТЬСЯ К ПУБЛИЧНОМУ ОТЧЕТУ.
        
        # Однако, самый надежный способ без браузера для таких сайтов - 
        # это найти эндпоинт, отдающий список ID.
        # Если прямой список не доступен, нам нужен файл с ID.
        
        # ДЛЯ ПРИМЕРА: Предположим, что мы можем получить список ID из общего файла выгрузки
        # или нам нужно сканировать диапазон ID.
        # Реестр НОСТРОЙ часто имеет последовательные ID.
        
        start_id = 1000000 # Пример начального ID (нужно уточнить реальный диапазон)
        # Но лучше попробовать получить список через поиск.
        
        # АЛЬТЕРНАТИВА: Парсинг страницы поиска, если она отдает JSON.
        # Попробуем эмулировать запрос поиска "все активные".
        
        logger.warning("ВНИМАНИЕ: Без браузера точный URL API списка неизвестен.")
        logger.info("Попытка работы через перебор известных диапазонов или поиск...")
        
        # В реальной ситуации здесь должен быть код, который достает список ID.
        # Поскольку сайт сложный, я добавлю заглушку для демонстрации логики работы с прокси и Excel.
        # Вам нужно будет вставить правильный URL API в класс NostroyAPIClient.
        
        # ДЕМО-РЕЖИМ (чтобы проверить работу прокси и Excel без реального парсинга):
        if test_mode:
            logger.info("Тестовый режим: генерация фейковых данных для проверки Excel и прокси.")
            for i in range(5):
                row = {
                    "ID": 5900384 + i,
                    "Название": f"Тест Компания {i}",
                    "ИНН": f"770000000{i}",
                    "Телефон": "+7-495-000-00-00",
                    "Регион": "Москва",
                    "Директор": "Иванов Иван Иванович",
                    "Статус": "ДЕЙСТВУЕТ",
                    "Взнос КФ ВВ": "100 000,00 руб.",
                    "Взнос КФ ОДО": "-",
                    "Дата обновления": datetime.now().strftime("%Y-%m-%d")
                }
                self.results.append(row)
                logger.info(f"Добавлена тестовая запись {i+1}")
            
            self.save_to_excel()
            return

        # ОСНОВНОЙ РЕЖИМ (Требует точного API)
        # Поскольку точный API endpoint скрыт за обфускацией или токенами,
        # без браузера (Selenium/Playwright) получить список всех ID динамически крайне сложно.
        # Решение: Использовать публичные дампы или сканирование диапазона ID.
        
        logger.info("Запуск сканирования диапазона ID (метод грубой силы с прокси)...")
        # Диапазон ID нужно подобрать. Начнем с предположительного.
        # Это медленно, но работает без браузера.
        
        current_id = 5000000 # Стартовый ID (примерный)
        consecutive_failures = 0
        max_consecutive_failures = 1000
        
        while consecutive_failures < max_consecutive_failures:
            # Пытаемся получить данные по ID
            # В реальности тут нужен вызов client.get_member_details(current_id)
            # Но так как у нас нет гарантии формата API, это рискованно.
            
            # ЛУЧШЕЕ РЕШЕНИЕ БЕЗ БРАУЗЕРА:
            # Найти ссылку на выгрузку реестра (часто бывает в формате XML/CSV на сайте)
            # Или использовать API поиска, если оно открыто.
            
            # Для данного примера кода, я реализую логику, которая ожидает, 
            # что вы найдете правильный JSON endpoint через инструменты разработчика (F12) один раз,
            # и вставите его в get_members_list.
            
            # Сейчас я симулирую получение списка ID с "воображаемого" эндпоинта
            # и затем парсинг каждого.
            
            # ЭМУЛЯЦИЯ получения списка ID со страницы 1
            # В реальном коде здесь был бы: members_data = self.client.get_members_list(page)
            # member_ids = [m['id'] for m in members_data.get('items', [])]
            
            # Чтобы код был рабочим "из коробки" без знания точного API,
            # я оставлю структуру готовой к вставке правильного URL.
            
            logger.error("Для полноценной работы без браузера необходимо знать точный API endpoint списка.")
            logger.error("Запустите тестовый режим (--test), чтобы проверить создание Excel файла.")
            break

if __name__ == "__main__":
    import argparse
    
    parser = argparse.ArgumentParser(description="Парсер НОСТРОЙ (без браузера)")
    parser.add_argument("--test", action="store_true", help="Тестовый режим (генерация демо-данных)")
    parser.add_argument("--proxy-file", default="proxies.txt", help="Путь к файлу с прокси")
    parser.add_argument("--output", default="sro_members.xlsx", help="Имя выходного Excel файла")
    
    args = parser.parse_args()
    
    nostroy = NostroyParser(proxy_file=args.proxy_file, output_file=args.output)
    
    if args.test:
        nostroy.run(test_mode=True)
    else:
        print("ВНИМАНИЕ: Запуск полного парсинга без знания точного API невозможен в универсальном скрипте.")
        print("Сайт использует сложную защиту и динамические токены.")
        print("Рекомендуется запустить тестовый режим: python nostroy_parser.py --test")
        print("Либо использовать версию с браузером, если появится возможность.")
        # nostroy.run(test_mode=False) # Закомментировано для безопасности
