#!/usr/bin/env python3
"""
Скрипт для парсинга действующих членов СРО с сайта reestr.nostroy.ru
Использует requests для прямого обращения к API
"""

import json
import time
import csv
import requests
from typing import List, Dict, Optional


def get_members_list(page: int = 1, per_page: int = 50) -> Optional[Dict]:
    """
    Получение списка компаний со страницы реестра
    
    Параметры:
        page: номер страницы
        per_page: количество записей на странице
    
    Возвращает:
        JSON ответ с данными или None
    """
    # Эмуляция запроса как из браузера
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'application/json, text/plain, */*',
        'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7',
        'Referer': 'https://reestr.nostroy.ru/sro/all/member/list',
        'Origin': 'https://reestr.nostroy.ru',
    }
    
    url = "https://reestr.nostroy.ru/api/v1/members"
    params = {
        'page': page,
        'per_page': per_page,
        'status': 'active'  # Только действующие члены
    }
    
    try:
        response = requests.get(url, params=params, headers=headers, timeout=30)
        if response.status_code == 200:
            return response.json()
        else:
            print(f"Ошибка при получении списка: {response.status_code}")
            return None
    except Exception as e:
        print(f"Ошибка запроса: {e}")
        return None


def get_member_details(member_id: int) -> Optional[Dict]:
    """
    Получение детальной информации о компании
    
    Параметры:
        member_id: ID компании
    
    Возвращает:
        JSON ответ с данными или None
    """
    headers = {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
        'Accept': 'application/json, text/plain, */*',
        'Accept-Language': 'ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7',
        'Referer': f'https://reestr.nostroy.ru/member/{member_id}',
    }
    
    url = f"https://reestr.nostroy.ru/api/v1/members/{member_id}"
    
    try:
        response = requests.get(url, headers=headers, timeout=30)
        if response.status_code == 200:
            return response.json()
        else:
            print(f"Ошибка при получении данных компании {member_id}: {response.status_code}")
            return None
    except Exception as e:
        print(f"Ошибка запроса компании {member_id}: {e}")
        return None


def parse_member_data(api_data: Dict) -> Dict:
    """
    Преобразование данных из API в требуемый формат
    
    Параметры:
        api_data: данные из API
    
    Возвращает:
        Словарь с отформатированными данными
    """
    data = {
        'id': api_data.get('id', ''),
        'name': '',
        'inn': '',
        'phone': '',
        'region': '',
        'director': '',
        'kf_vred': '',
        'kf_dogovor': '',
        'status': ''
    }
    
    # Название компании
    if 'full_name' in api_data:
        data['name'] = api_data['full_name']
    elif 'name' in api_data:
        data['name'] = api_data['name']
    elif 'short_name' in api_data:
        data['name'] = api_data['short_name']
    
    # ИНН
    if 'inn' in api_data:
        data['inn'] = str(api_data['inn'])
    
    # Телефон
    if 'phone' in api_data:
        data['phone'] = api_data['phone']
    elif 'contact_phone' in api_data:
        data['phone'] = api_data['contact_phone']
    
    # Регион
    if 'region' in api_data:
        if isinstance(api_data['region'], dict):
            data['region'] = api_data['region'].get('name', '')
        else:
            data['region'] = str(api_data['region'])
    
    if 'region_name' in api_data:
        data['region'] = api_data['region_name']
    
    # Генеральный директор
    if 'director' in api_data:
        if isinstance(api_data['director'], dict):
            director_parts = []
            if api_data['director'].get('last_name'):
                director_parts.append(api_data['director']['last_name'])
            if api_data['director'].get('first_name'):
                director_parts.append(api_data['director']['first_name'])
            if api_data['director'].get('middle_name'):
                director_parts.append(api_data['director']['middle_name'])
            data['director'] = ' '.join(director_parts)
        else:
            data['director'] = str(api_data['director'])
    
    if 'ceo' in api_data:
        data['director'] = api_data['ceo']
    
    if 'general_director' in api_data:
        data['director'] = api_data['general_director']
    
    # Статус
    if 'status' in api_data:
        status = api_data['status']
        if isinstance(status, dict):
            data['status'] = status.get('name', '')
        else:
            data['status'] = str(status)
    
    if 'is_active' in api_data:
        data['status'] = 'действующий' if api_data['is_active'] else 'неактивный'
    
    # Взносы в компенсационные фонды
    if 'compensation_funds' in api_data:
        funds = api_data['compensation_funds']
        if isinstance(funds, list):
            for fund in funds:
                if isinstance(fund, dict):
                    fund_type = fund.get('type', '')
                    amount = fund.get('amount', '')
                    
                    if 'возмещения вреда' in str(fund_type).lower() or 'vred' in str(fund_type).lower():
                        if amount:
                            data['kf_vred'] = f"{amount} рублей"
                    
                    if 'договорных обязательств' in str(fund_type).lower() or 'dogovor' in str(fund_type).lower():
                        if amount:
                            data['kf_dogovor'] = f"{amount} рублей"
                        else:
                            data['kf_dogovor'] = '-'
    
    if 'kf_vred_amount' in api_data:
        data['kf_vred'] = f"{api_data['kf_vred_amount']} рублей"
    
    if 'kf_dogovor_amount' in api_data:
        amount = api_data['kf_dogovor_amount']
        data['kf_dogovor'] = f"{amount} рублей" if amount else '-'
    
    return data


def main():
    print("Запуск парсера реестра НОСТРОЙ...")
    print("=" * 50)
    
    all_members = []
    page = 1
    total_pages = 1
    total_count = 0
    
    # Шаг 1: Получаем список всех компаний
    print("\n=== Сбор списка компаний ===")
    
    while page <= total_pages:
        print(f"Обработка страницы {page}/{total_pages}...")
        
        result = get_members_list(page=page, per_page=50)
        
        if result is None:
            print("Не удалось получить данные, пробуем еще раз...")
            time.sleep(5)
            result = get_members_list(page=page, per_page=50)
            
            if result is None:
                print("Повторная попытка не удалась, завершаем")
                break
        
        # Получаем информацию о пагинации
        if 'data' in result:
            members = result['data']
            if isinstance(members, list):
                for member in members:
                    if isinstance(member, dict):
                        member_id = member.get('id')
                        if member_id:
                            all_members.append(member_id)
        
        # Обновляем информацию о пагинации
        if 'meta' in result:
            meta = result['meta']
            if 'last_page' in meta:
                total_pages = meta['last_page']
            if 'total' in meta:
                total_count = meta['total']
        elif 'pagination' in result:
            pagination = result['pagination']
            if 'total_pages' in pagination:
                total_pages = pagination['total_pages']
            if 'total' in pagination:
                total_count = pagination['total']
        elif 'total' in result:
            total_count = result['total']
            # Вычисляем количество страниц
            if 'per_page' in result:
                per_page = result['per_page']
                total_pages = (total_count + per_page - 1) // per_page
        
        print(f"Найдено компаний: {len(all_members)} из ~{total_count}")
        
        page += 1
        time.sleep(1)  # Пауза между запросами
    
    print(f"\nВсего найдено компаний: {len(all_members)}")
    
    # Сохраняем ID в файл
    with open('member_ids.json', 'w', encoding='utf-8') as f:
        json.dump(all_members, f, ensure_ascii=False, indent=2)
    print("ID компаний сохранены в member_ids.json")
    
    # Шаг 2: Получаем детальную информацию по каждой компании
    print("\n=== Парсинг данных компаний ===")
    parsed_data = []
    
    for i, member_id in enumerate(all_members, 1):
        print(f"[{i}/{len(all_members)}] Обработка компании {member_id}...")
        
        details = get_member_details(member_id)
        
        if details:
            parsed = parse_member_data(details)
            
            # Добавляем только действующих членов
            if parsed.get('status') == 'действующий' or parsed.get('is_active') or (parsed.get('name') and parsed.get('inn')):
                parsed_data.append(parsed)
        
        # Пауза каждые 10 запросов
        if i % 10 == 0:
            time.sleep(2)
    
    print(f"\nВсего обработано компаний: {len(parsed_data)}")
    
    # Сохранение результатов
    with open('sro_members.json', 'w', encoding='utf-8') as f:
        json.dump(parsed_data, f, ensure_ascii=False, indent=2)
    print("Данные сохранены в sro_members.json")
    
    # Сохранение в CSV
    if parsed_data:
        with open('sro_members.csv', 'w', encoding='utf-8', newline='') as f:
            fieldnames = ['id', 'name', 'inn', 'phone', 'region', 'director', 'kf_vred', 'kf_dogovor', 'status']
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(parsed_data)
        print("Данные сохранены в sro_members.csv")
    
    # Вывод примера данных
    if parsed_data:
        print("\n=== Пример данных (первая компания) ===")
        sample = parsed_data[0]
        print(f"Название: {sample.get('name', '')}")
        print(f"ИНН: {sample.get('inn', '')}")
        print(f"Телефон: {sample.get('phone', '')}")
        print(f"Регион: {sample.get('region', '')}")
        print(f"Генеральный директор: {sample.get('director', '')}")
        print(f"КФ возмещения вреда: {sample.get('kf_vred', '')}")
        print(f"КФ договорных обязательств: {sample.get('kf_dogovor', '')}")
    
    print("\nПарсинг завершен!")


if __name__ == "__main__":
    main()
