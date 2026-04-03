import os
import requests
from bs4 import BeautifulSoup
import time
import openpyxl

# Путь к директории проекта
PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))

HEADERS = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'}


def get_page(url):
    """Загрузка страницы с обработкой ошибок."""
    try:
        page = requests.get(url, headers=HEADERS, timeout=15)
        if page.status_code == 200:
            return BeautifulSoup(page.content, 'html.parser')
    except Exception as e:
        print(f"  Ошибка загрузки {url}: {e}")
    return None


def get_faculty_urls():
    """Получение списка URL факультетов."""
    base_url = 'https://www.omgtu.ru'
    soup = get_page(f'{base_url}/general_information/faculties/')
    if not soup:
        return []

    pagecontent = soup.find('div', id='pagecontent')
    faculty_urls = []
    if pagecontent:
        ul = pagecontent.find('ul')
        if ul:
            for li in ul.find_all('li'):
                a = li.find('a')
                if a and a.get('href'):
                    url = a['href'] if a['href'].startswith('http') else f'{base_url}{a["href"]}'
                    faculty_urls.append({'name': a.text.strip(), 'url': url})
    return faculty_urls


def get_departments_from_faculty(soup):
    """Получение списка кафедр из sidebar факультета."""
    departments = []
    sidebar = soup.find(class_='sidebar')
    if sidebar:
        links = sidebar.find_all('a', class_='sidebar-menu__link')
        for link in links:
            name = link.text.strip()
            href = link.get('href', '')
            if name.lower().startswith('кафедра'):
                departments.append({'name': name, 'url': href})
    return departments


def find_employees_page_url(soup, base_url):
    """Поиск ссылки на страницу 'Состав кафедры'."""
    sidebar = soup.find(class_='sidebar')
    if sidebar:
        links = sidebar.find_all('a')
        for link in links:
            text = link.text.strip().lower()
            if text == 'состав кафедры':
                href = link.get('href', '')
                if href:
                    return href if href.startswith('http') else f'{base_url}{href}'
    return None


def get_k_employees_from_page(soup):
    """Получение сотрудников с фамилией на 'К' со страницы состава кафедры."""
    if not soup:
        return []

    pagecontent = soup.find(id='pagecontent')
    if not pagecontent:
        return []

    names = []
    links = pagecontent.find_all('a')
    for link in links:
        href = link.get('href', '')
        if '/ecab/persons/' in href:
            name = link.text.strip()
            if name.startswith('К'):
                names.append(name)
    return names


def parse_all():
    """Парсинг всех данных: факультеты, кафедры, сотрудники на 'К'."""
    base_url = 'https://www.omgtu.ru'
    faculty_list = get_faculty_urls()
    print(f"Найдено факультетов: {len(faculty_list)}")

    all_faculties = []
    all_departments = []
    all_employees = []
    seen_names = set()
    processed_urls = set()

    for faculty_info in faculty_list:
        faculty_url = faculty_info['url']
        faculty_name = faculty_info['name']
        all_faculties.append(faculty_name)
        print(f"\nЗагружаем факультет: {faculty_name}")

        soup = get_page(faculty_url)
        if not soup:
            continue

        departments = get_departments_from_faculty(soup)
        print(f"  Найдено кафедр: {len(departments)}")

        for dept in departments:
            dept_url = dept['url']
            full_dept_url = dept_url if dept_url.startswith('http') else f'{base_url}{dept_url}'

            if full_dept_url in processed_urls:
                continue
            processed_urls.add(full_dept_url)

            all_departments.append({'name': dept['name'], 'faculty': faculty_name})
            print(f"  Кафедра: {dept['name']}")

            dept_soup = get_page(full_dept_url)
            if not dept_soup:
                continue

            employees_url = find_employees_page_url(dept_soup, base_url)
            if employees_url:
                emp_soup = get_page(employees_url)
                if emp_soup:
                    k_names = get_k_employees_from_page(emp_soup)
                    if k_names:
                        for name in k_names:
                            if name not in seen_names:
                                seen_names.add(name)
                                all_employees.append({'name': name, 'department': dept['name']})
                        print(f"    Найдено на 'К': {len(k_names)}")
            else:
                print(f"    Страница сотрудников не найдена")

            time.sleep(0.5)

        time.sleep(0.5)

    # Записываем в Excel
    output_path = os.path.join(PROJECT_DIR, 'omgtu_data.xlsx')
    wb = openpyxl.Workbook()

    # Лист 1: Факультеты
    ws1 = wb.active
    ws1.title = "Факультеты"
    ws1.append(["№", "Название факультета"])
    for i, faculty in enumerate(all_faculties, 1):
        ws1.append([i, faculty])

    # Лист 2: Кафедры
    ws2 = wb.create_sheet("Кафедры")
    ws2.append(["№", "Название кафедры", "Факультет"])
    for i, dept in enumerate(all_departments, 1):
        ws2.append([i, dept['name'], dept['faculty']])

    # Лист 3: Сотрудники (фамилии на К)
    ws3 = wb.create_sheet("Сотрудники на К")
    ws3.append(["№", "ФИО", "Кафедра"])
    for i, emp in enumerate(all_employees, 1):
        ws3.append([i, emp['name'], emp['department']])

    wb.save(output_path)

    print(f"\n{'='*50}")
    print(f"Факультетов: {len(all_faculties)}")
    print(f"Кафедр: {len(all_departments)}")
    print(f"Сотрудников на 'К': {len(all_employees)}")
    print(f"Результат записан в {output_path}")


if __name__ == '__main__':
    parse_all()
