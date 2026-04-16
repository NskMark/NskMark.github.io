#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Парсер реестра НОСТРОЙ (reestr.nostroy.ru)
С поддержкой прокси и экспортом в Excel.
Использует Selenium с headless браузером.

ВАЖНО: Для работы требуется установленный браузер (Chrome/Chromium) и драйвер.
Если установка браузера невозможна, см. альтернативное решение в README.
"""

import json
import csv
import time
import random
import re
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Optional, Any

try:
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options
    from selenium.webdriver.chrome.service import Service
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.common.exceptions import (
        TimeoutException, 
        WebDriverException,
        NoSuchElementException
    )
    SELENIUM_AVAILABLE = True
except ImportError:
    SELENIUM_AVAILABLE = False
    print("⚠️  Selenium не установлен. Установите: pip install selenium")

try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False
    print("⚠️  Pandas не установлен. Установите: pip install pandas openpyxl")


class ProxyManager:
    """Менеджер прокси для ротации и проверки"""
    
    def __init__(self, proxy_file: str = "proxies.txt"):
        self.proxy_file = Path(proxy_file)
        self.proxies: List[str] = []
        self.current_index = 0
        self.failed_proxies: set = set()
        self.load_proxies()
    
    def load_proxies(self):
        """Загрузка прокси из файла"""
        if not self.proxy_file.exists():
            print(f"⚠️  Файл {self.proxy_file} не найден. Работа без прокси.")
            return
        
        with open(self.proxy_file, 'r', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                # Пропускаем комментарии и пустые строки
                if not line or line.startswith('#'):
                    continue
                self.proxies.append(line)
        
        print(f"✅ Загружено {len(self.proxies)} прокси")
    
    def get_next_proxy(self) -> Optional[str]:
        """Получение следующего рабочего прокси"""
        if not self.proxies:
            return None
        
        # Пробуем найти рабочий прокси
        attempts = 0
        while attempts < len(self.proxies):
            proxy = self.proxies[self.current_index]
            self.current_index = (self.current_index + 1) % len(self.proxies)
            
            if proxy not in self.failed_proxies:
                return proxy
            
            attempts += 1
        
        # Если все прокси заблокированы, пробуем снова (возможно, они разблокировались)
        self.failed_proxies.clear()
        return self.proxies[0] if self.proxies else None
    
    def mark_failed(self, proxy: str):
        """Отметить прокси как нерабочий"""
        self.failed_proxies.add(proxy)
        print(f"❌ Прокси {proxy} помечен как нерабочий")
    
    def get_selenium_proxy(self, proxy_url: str) -> Optional[str]:
        """Конвертация прокси в формат для Selenium"""
        if not proxy_url:
            return None
        
        # Selenium принимает прокси в формате host:port или user:password@host:port
        # Удаляем протокол если есть
        clean_proxy = re.sub(r'^https?://', '', proxy_url)
        clean_proxy = re.sub(r'^socks5?://', '', clean_proxy)
        
        return clean_proxy


class NostroyParser:
    """Парсер реестра НОСТРОЙ"""
    
    BASE_URL = "https://reestr.nostroy.ru"
    LIST_URL = "https://reestr.nostroy.ru/sro/all/member/list"
    
    def __init__(self, proxy_file: str = "proxies.txt", output_dir: str = "output"):
        self.proxy_manager = ProxyManager(proxy_file)
        self.output_dir = Path(output_dir)
        self.output_dir.mkdir(exist_ok=True)
        
        self.driver: Optional[webdriver.Chrome] = None
        self.members_data: List[Dict[str, Any]] = []
        self.processed_ids: set = set()
        
    def setup_driver(self, proxy_url: Optional[str] = None) -> bool:
        """Настройка WebDriver с прокси"""
        if not SELENIUM_AVAILABLE:
            print("❌ Selenium недоступен")
            return False
        
        options = Options()
        options.add_argument('--headless=new')
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--disable-gpu')
        options.add_argument('--window-size=1920,1080')
        options.add_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')
        
        # Настройки для избежания детектирования
        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_experimental_option('excludeSwitches', ['enable-automation'])
        options.add_experimental_option('useAutomationExtension', False)
        
        # Настройка прокси
        if proxy_url:
            clean_proxy = self.proxy_manager.get_selenium_proxy(proxy_url)
            if clean_proxy:
                options.add_argument(f'--proxy-server={clean_proxy}')
                print(f"🔄 Используем прокси: {clean_proxy}")
        
        try:
            # Пробуем найти chromedriver
            service = Service()
            self.driver = webdriver.Chrome(service=service, options=options)
            self.driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
            return True
        except Exception as e:
            print(f"❌ Ошибка запуска WebDriver: {e}")
            return False
    
    def wait_for_page_load(self, timeout: int = 30):
        """Ожидание загрузки страницы"""
        if not self.driver:
            return
        
        try:
            WebDriverWait(self.driver, timeout).until(
                lambda d: d.execute_script("return document.readyState") == "complete"
            )
        except TimeoutException:
            print("⚠️  Таймаут загрузки страницы")
    
    def extract_member_ids_from_list(self) -> List[str]:
        """Извлечение ID компаний со страницы списка"""
        member_ids = []
        
        if not self.driver:
            return member_ids
        
        try:
            # Ждем появления таблицы или списка
            WebDriverWait(self.driver, 30).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "a[href*='/member/']"))
            )
            
            # Ищем все ссылки на страницы участников
            links = self.driver.find_elements(By.CSS_SELECTOR, "a[href*='/member/']")
            
            for link in links:
                href = link.get_attribute('href')
                if href:
                    # Извлекаем ID из URL
                    match = re.search(r'/member/(\d+)', href)
                    if match:
                        member_id = match.group(1)
                        if member_id not in self.processed_ids:
                            member_ids.append(member_id)
            
            print(f"📋 Найдено {len(member_ids)} новых ID на текущей странице")
            
        except Exception as e:
            print(f"⚠️  Ошибка извлечения ID: {e}")
        
        return member_ids
    
    def navigate_to_page(self, url: str, page_num: int = 1) -> bool:
        """Навигация на страницу с обработкой ошибок"""
        if not self.driver:
            return False
        
        try:
            # Добавляем параметр страницы если нужно
            if page_num > 1:
                separator = '&' if '?' in url else '?'
                full_url = f"{url}{separator}page={page_num}"
            else:
                full_url = url
            
            self.driver.get(full_url)
            self.wait_for_page_load()
            time.sleep(random.uniform(2, 4))  # Случайная задержка
            
            return True
            
        except Exception as e:
            print(f"❌ Ошибка навигации: {e}")
            return False
    
    def parse_member_page(self, member_id: str) -> Optional[Dict[str, Any]]:
        """Парсинг страницы участника"""
        if not self.driver:
            return None
        
        url = f"{self.BASE_URL}/member/{member_id}"
        
        try:
            self.driver.get(url)
            self.wait_for_page_load()
            time.sleep(random.uniform(1, 3))
            
            # Проверяем, что страница существует
            if "404" in self.driver.title or "не найдена" in self.driver.page_source.lower():
                print(f"❌ Страница {member_id} не найдена")
                return None
            
            data = {
                'id': member_id,
                'url': url,
                'parsed_at': datetime.now().isoformat(),
                'name': '',
                'inn': '',
                'phone': '',
                'region': '',
                'director': '',
                'fund_damage_compensation': '',
                'fund_contract_obligations': '',
                'status': 'active'
            }
            
            # Парсим основные данные
            page_source = self.driver.page_source
            
            # Название компании
            name_selectors = [
                "h1",
                ".member-name",
                "[class*='name']",
                "title"
            ]
            for selector in name_selectors:
                try:
                    element = self.driver.find_element(By.CSS_SELECTOR, selector)
                    if element and element.text.strip():
                        data['name'] = element.text.strip()
                        break
                except:
                    continue
            
            # ИНН
            inn_patterns = [
                r'ИНН[:\s]*(\d{10,12})',
                r'inn[:\s]*(\d{10,12})',
            ]
            for pattern in inn_patterns:
                match = re.search(pattern, page_source, re.IGNORECASE)
                if match:
                    data['inn'] = match.group(1)
                    break
            
            # Телефон
            phone_patterns = [
                r'(\+7[\s\-]?\(?\d{3}\)?[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2})',
                r'(\+7[\s\-]?\d{3}[\s\-]?\d{3}[\s\-]?\d{2}[\s\-]?\d{2})',
            ]
            for pattern in phone_patterns:
                match = re.search(pattern, page_source)
                if match:
                    data['phone'] = match.group(1)
                    break
            
            # Регион
            region_patterns = [
                r'Регион[:\s]*([^<,\n]+)',
                r'регион[:\s]*([^<,\n]+)',
            ]
            for pattern in region_patterns:
                match = re.search(pattern, page_source, re.IGNORECASE)
                if match:
                    data['region'] = match.group(1).strip()
                    break
            
            # Генеральный директор
            director_patterns = [
                r'Генеральный директор[:\s]*([^<,\n]+)',
                r'директор[:\s]*([^<,\n]+)',
                r'Руководитель[:\s]*([^<,\n]+)',
            ]
            for pattern in director_patterns:
                match = re.search(pattern, page_source, re.IGNORECASE)
                if match:
                    data['director'] = match.group(1).strip()
                    break
            
            # Взносы в компенсационные фонды
            fund_patterns = [
                (r'компенсационный фонд возмещения вреда[:\s]*([\d\s,]+(?:рублей|руб)?)', 'fund_damage_compensation'),
                (r'компенсационный фонд обеспечения договорных обязательств[:\s]*([\d\s,]+(?:рублей|руб)?|-)', 'fund_contract_obligations'),
            ]
            
            for pattern, field in fund_patterns:
                match = re.search(pattern, page_source, re.IGNORECASE)
                if match:
                    value = match.group(1).strip()
                    if value:
                        data[field] = value
            
            # Проверка статуса (действующий член)
            status_indicators = ['действующий', 'active', 'член сро', 'действителен']
            for indicator in status_indicators:
                if indicator in page_source.lower():
                    data['status'] = 'active'
                    break
            
            if data['name']:
                print(f"✅ Спаршено: {data['name']} (ИНН: {data['inn']})")
                return data
            else:
                print(f"⚠️  Не удалось извлечь название для ID {member_id}")
                return None
                
        except Exception as e:
            print(f"❌ Ошибка парсинга страницы {member_id}: {e}")
            return None
    
    def save_to_excel(self, filename: str = "sro_members.xlsx"):
        """Сохранение данных в Excel"""
        if not self.members_data:
            print("⚠️  Нет данных для сохранения")
            return
        
        if not PANDAS_AVAILABLE:
            print("❌ Pandas недоступен. Сохраняем в CSV.")
            self.save_to_csv(filename.replace('.xlsx', '.csv'))
            return
        
        filepath = self.output_dir / filename
        
        df = pd.DataFrame(self.members_data)
        
        # Переупорядочиваем колонки
        column_order = [
            'id', 'name', 'inn', 'phone', 'region', 'director',
            'fund_damage_compensation', 'fund_contract_obligations',
            'status', 'url', 'parsed_at'
        ]
        
        # Добавляем только существующие колонки
        existing_columns = [col for col in column_order if col in df.columns]
        df = df[existing_columns]
        
        # Сохраняем в Excel
        df.to_excel(filepath, index=False, engine='openpyxl')
        print(f"✅ Данные сохранены в {filepath}")
        
        # Также сохраняем в CSV для совместимости
        self.save_to_csv(filename.replace('.xlsx', '.csv'))
    
    def save_to_csv(self, filename: str = "sro_members.csv"):
        """Сохранение данных в CSV"""
        if not self.members_data:
            return
        
        filepath = self.output_dir / filename
        
        with open(filepath, 'w', newline='', encoding='utf-8-sig') as f:
            if self.members_data:
                writer = csv.DictWriter(f, fieldnames=self.members_data[0].keys())
                writer.writeheader()
                writer.writerows(self.members_data)
        
        print(f"✅ Данные сохранены в {filepath}")
    
    def save_to_json(self, filename: str = "sro_members.json"):
        """Сохранение данных в JSON"""
        filepath = self.output_dir / filename
        
        with open(filepath, 'w', encoding='utf-8') as f:
            json.dump(self.members_data, f, ensure_ascii=False, indent=2)
        
        print(f"✅ Данные сохранены в {filepath}")
    
    def run(self, max_pages: int = 100, max_members: int = None):
        """Запуск парсинга"""
        print("🚀 Запуск парсера НОСТРОЙ")
        print(f"📁 Выходная директория: {self.output_dir}")
        
        if not SELENIUM_AVAILABLE:
            print("❌ Selenium не установлен. Установка: pip install selenium")
            return
        
        if not PANDAS_AVAILABLE:
            print("⚠️  Pandas не установлен. Экспорт в Excel будет недоступен.")
        
        # Загружаем ранее обработанные ID если есть
        members_file = self.output_dir / "sro_members.json"
        if members_file.exists():
            with open(members_file, 'r', encoding='utf-8') as f:
                loaded_data = json.load(f)
                self.members_data = loaded_data
                self.processed_ids = {item['id'] for item in loaded_data}
                print(f"📊 Загружено {len(self.processed_ids)} ранее обработанных записей")
        
        current_proxy = self.proxy_manager.get_next_proxy()
        
        if not self.setup_driver(current_proxy):
            print("❌ Не удалось запустить браузер")
            return
        
        try:
            page = 1
            total_members = 0
            
            while page <= max_pages:
                print(f"\n📄 Обработка страницы {page}")
                
                # Проверяем необходимость смены прокси каждые 5 страниц
                if page % 5 == 0 and self.proxy_manager.proxies:
                    new_proxy = self.proxy_manager.get_next_proxy()
                    if new_proxy != current_proxy:
                        print(f"🔄 Смена прокси: {new_proxy}")
                        current_proxy = new_proxy
                        self.driver.quit()
                        if not self.setup_driver(current_proxy):
                            print("❌ Не удалось перезапустить браузер с новым прокси")
                            break
                
                if not self.navigate_to_page(self.LIST_URL, page):
                    print("❌ Не удалось загрузить страницу списка")
                    break
                
                # Извлекаем ID со страницы
                member_ids = self.extract_member_ids_from_list()
                
                if not member_ids:
                    print("ℹ️  Больше нет страниц или достигнут конец списка")
                    break
                
                # Парсим каждого участника
                for member_id in member_ids:
                    if max_members and total_members >= max_members:
                        print(f"\n⏹️  Достигнут лимит {max_members} участников")
                        break
                    
                    if member_id in self.processed_ids:
                        continue
                    
                    data = self.parse_member_page(member_id)
                    
                    if data:
                        self.members_data.append(data)
                        self.processed_ids.add(member_id)
                        total_members += 1
                        
                        # Сохраняем прогресс каждые 10 записей
                        if total_members % 10 == 0:
                            self.save_to_json()
                            self.save_to_excel()
                            print(f"💾 Прогресс сохранен: {total_members} записей")
                    
                    # Небольшая задержка между запросами
                    time.sleep(random.uniform(0.5, 1.5))
                
                if max_members and total_members >= max_members:
                    break
                
                page += 1
            
            # Финальное сохранение
            print(f"\n🎉 Парсинг завершен!")
            print(f"📊 Всего обработано: {total_members} участников")
            
            self.save_to_json()
            self.save_to_excel()
            self.save_to_csv()
            
        except KeyboardInterrupt:
            print("\n⚠️  Парсинг прерван пользователем")
        finally:
            if self.driver:
                self.driver.quit()
                print("🔒 Браузер закрыт")


def main():
    """Точка входа"""
    import argparse
    
    parser = argparse.ArgumentParser(description='Парсер реестра НОСТРОЙ')
    parser.add_argument('--proxy-file', default='proxies.txt', help='Файл со списком прокси')
    parser.add_argument('--output-dir', default='output', help='Директория для вывода')
    parser.add_argument('--max-pages', type=int, default=100, help='Максимальное количество страниц')
    parser.add_argument('--max-members', type=int, default=None, help='Максимальное количество участников')
    parser.add_argument('--test', action='store_true', help='Тестовый режим (парсинг 1 страницы)')
    
    args = parser.parse_args()
    
    if args.test:
        args.max_pages = 1
        args.max_members = 10
    
    nst_parser = NostroyParser(
        proxy_file=args.proxy_file,
        output_dir=args.output_dir
    )
    
    nst_parser.run(
        max_pages=args.max_pages,
        max_members=args.max_members
    )


if __name__ == '__main__':
    main()
