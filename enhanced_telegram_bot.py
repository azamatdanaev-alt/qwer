import os
import glob
import pandas as pd
import sys
from telegram import Update, ReplyKeyboardMarkup, InlineKeyboardMarkup, InlineKeyboardButton
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, CallbackQueryHandler, ContextTypes, filters
import re

# Исправление кодировки для Windows
if sys.platform == "win32":
    import codecs
    sys.stdout = codecs.getwriter("utf-8")(sys.stdout.detach())
    sys.stderr = codecs.getwriter("utf-8")(sys.stderr.detach())

# 🔑 Токен
TELEGRAM_BOT_TOKEN = "7872730835:AAHZl3atNMfWh-BQMk3RsAvgFLuj5iJ-rX4"

# 📁 Пути
FOLDER_PATH = r"Z:\Marketing\Талгатов Азамат\Данные\Остатки"
CLASSIFIER_PATH = r"Z:\Marketing\Талгатов Азамат\4bot\naimgroup.xlsx"
CLASSIFIER_SHEET = "Классификатор"
PRICE_FOLDER = r"C:\Users\talgatovat\Dropbox\ФОРМЫ"
SRTF_PATH = r"Z:\Marketing\Талгатов Азамат\4bot\srtf.xlsx"
SRTF_SHEET = "Номенклатура"
DANYE_PATH = r"Z:\Marketing\Талгатов Азамат\4bot\DANYE.xlsx"

# 📌 Глобальные переменные
classifier_df = None
price_df = None
srtf_df = None
product_search_system = None

# Клавиатура
main_menu = ReplyKeyboardMarkup(
    [["📦 Найти артикул", "🔍 Поиск по названию"], ["🔄 Подобрать аналоги", "ℹ️ Помощь"]],
    resize_keyboard=True
)

# ✅ РАСШИРЕННЫЙ ПАРСИНГ ХАРАКТЕРИСТИК
def parse_product_characteristics(name: str) -> dict:
    """Извлекает характеристики из названия товара"""
    characteristics = {
        'amperage': [],      # Ампераж (16A, 25A)
        'voltage': [],       # Напряжение (220В, 380В)
        'color': [],         # Цвет (K01, KNN, белый)
        'keys': [],          # Количество клавиш (1-кл., 2-кл.)
        'places': [],        # Количество мест (1-мест., 2-мест.)
        'protection': [],    # Степень защиты (IP20, IP44)
        'power': [],         # Мощность (100Вт, 60W)
        'size': [],          # Размеры (16x16, 45x45)
        'modules': [],       # Количество модулей (1-мод., 2-мод.)
        'series': [],        # Серия (FORTE&PIANO, BRITE)
        'brand': [],         # Бренд (IEK, ABB)
        'material': [],      # Материал (пластик, металл)
        'connection': [],    # Тип подключения (винтовое, быстрозажимное)
        'poles': []          # Количество полюсов (1P, 2P, 3P)
    }
    
    name_upper = name.upper()
    
    # Ампераж (16A, 25A, 16 А, 16АМП)
    amperage_patterns = [
        r'(\d+)\s*[АA](?![А-Я\w])',  # 16A, 25А
        r'(\d+)\s*АМП',               # 16АМП
        r'(\d+)\s*АМПЕР'              # 16АМПЕР
    ]
    for pattern in amperage_patterns:
        matches = re.findall(pattern, name_upper)
        characteristics['amperage'].extend([f"{a}A" for a in matches])
    
    # Напряжение (220В, 380В, 12V, 24В)
    voltage_patterns = [
        r'(\d+)\s*[ВV](?![А-Я\w])',   # 220В, 380V
        r'(\d+)\s*ВОЛЬТ'               # 220ВОЛЬТ
    ]
    for pattern in voltage_patterns:
        matches = re.findall(pattern, name_upper)
        characteristics['voltage'].extend([f"{v}В" for v in matches])
    
    # Цвет (K01, KNN, цветовые коды и названия)
    color_patterns = [
        r'K\d{2}',           # K01, K02, K10
        r'KNN',              # KNN
        r'БЕЛЫЙ',            # белый
        r'ЧЕРНЫЙ',           # черный
        r'СЕРЫЙ',            # серый
        r'КОРИЧНЕВЫЙ',       # коричневый
        r'СЛОНОВАЯ\s*КОСТЬ', # слоновая кость
        r'АНТРАЦИТ',         # антрацит
        r'БЕЖЕВЫЙ',          # бежевый
        r'ЖЕМЧУГ',           # жемчуг
        r'АЛЮМИНИЙ',         # алюминий
        r'ТИТАН',            # титан
        r'НИКЕЛЬ',           # никель
        r'ГРАФИТ'            # графит
    ]
    for pattern in color_patterns:
        matches = re.findall(pattern, name_upper)
        characteristics['color'].extend(matches)
    
    # Количество клавиш (1-кл., 2-кл., 3-кл., одноклавишный)
    keys_patterns = [
        r'(\d+)-КЛ',                    # 1-кл., 2-кл.
        r'(\d+)\s*КЛАВИШ',              # 2клавишный
        r'ОДНОКЛАВИШН',                 # одноклавишный
        r'ДВУХКЛАВИШН',                 # двухклавишный
        r'ТРЕХКЛАВИШН'                  # трехклавишный
    ]
    special_keys = {
        'ОДНОКЛАВИШН': '1-кл.',
        'ДВУХКЛАВИШН': '2-кл.',
        'ТРЕХКЛАВИШН': '3-кл.'
    }
    
    for pattern in keys_patterns[:2]:  # Числовые паттерны
        matches = re.findall(pattern, name_upper)
        characteristics['keys'].extend([f"{k}-кл." for k in matches])
    
    for word, replacement in special_keys.items():
        if word in name_upper:
            characteristics['keys'].append(replacement)
    
    # Количество мест (1-мест., 2-мест., универсальные розетки)
    places_patterns = [
        r'(\d+)-МЕСТ',                  # 1-мест., 2-мест.
        r'(\d+)\s*МЕСТН',               # 2местный
        r'ОДНОМЕСТН',                   # одноместный
        r'ДВУХМЕСТН'                    # двухместный
    ]
    special_places = {
        'ОДНОМЕСТН': '1-мест.',
        'ДВУХМЕСТН': '2-мест.'
    }
    
    for pattern in places_patterns[:2]:  # Числовые паттерны
        matches = re.findall(pattern, name_upper)
        characteristics['places'].extend([f"{p}-мест." for p in matches])
    
    for word, replacement in special_places.items():
        if word in name_upper:
            characteristics['places'].append(replacement)
    
    # Степень защиты (IP20, IP44, IP65)
    protection_matches = re.findall(r'IP\d{2}', name_upper)
    characteristics['protection'].extend(protection_matches)
    
    # Мощность (100Вт, 60W, 25ВТ)
    power_patterns = [
        r'(\d+)\s*[ВW][ТT]?(?![А-Я\w])',  # 100Вт, 60W
        r'(\d+)\s*ВАТТ'                    # 100ВАТТ
    ]
    for pattern in power_patterns:
        matches = re.findall(pattern, name_upper)
        characteristics['power'].extend([f"{p}Вт" for p in matches])
    
    # Размеры (16x16, 45x45, 16х16)
    size_matches = re.findall(r'(\d+)[xх](\d+)', name_upper)
    characteristics['size'].extend([f"{s[0]}x{s[1]}" for s in size_matches])
    
    # Количество модулей (1-мод., 2-мод.)
    modules_matches = re.findall(r'(\d+)-МОД', name_upper)
    characteristics['modules'].extend([f"{m}-мод." for m in modules_matches])
    
    # Количество полюсов (1P, 2P, 3P, 4P, 1П, 2П)
    poles_patterns = [
        r'(\d+)[PП](?![А-Я\w])',         # 1P, 2П
        r'(\d+)\s*ПОЛ',                   # 2полюсный
        r'ОДНОПОЛЮСН',                    # однополюсный
        r'ДВУХПОЛЮСН',                    # двухполюсный
        r'ТРЕХПОЛЮСН',                    # трехполюсный
        r'ЧЕТЫРЕХПОЛЮСН'                  # четырехполюсный
    ]
    special_poles = {
        'ОДНОПОЛЮСН': '1P',
        'ДВУХПОЛЮСН': '2P',
        'ТРЕХПОЛЮСН': '3P',
        'ЧЕТЫРЕХПОЛЮСН': '4P'
    }
    
    for pattern in poles_patterns[:2]:  # Числовые паттерны
        matches = re.findall(pattern, name_upper)
        characteristics['poles'].extend([f"{p}P" for p in matches])
    
    for word, replacement in special_poles.items():
        if word in name_upper:
            characteristics['poles'].append(replacement)
    
    # Серия (FORTE&PIANO, BRITE, CLASSIC)
    series_patterns = [
        r'FORTE&PIANO', r'FORTE\&PIANO', r'BRITE', r'CLASSIC', 
        r'PIANO', r'FORTE', r'ЭЛИТ', r'СТАНДАРТ', r'БАЗОВЫЙ'
    ]
    for pattern in series_patterns:
        if re.search(pattern, name_upper):
            characteristics['series'].append(pattern.replace('&', '&'))
    
    # Бренд (IEK, ABB, SCHNEIDER)
    brand_patterns = [
        r'IEK', r'АВВ', r'ABB', r'SCHNEIDER', r'ШНАЙДЕР', 
        r'LEGRAND', r'ЛЕГРАНД', r'SIEMENS', r'СИМЕНС'
    ]
    for pattern in brand_patterns:
        if re.search(pattern, name_upper):
            characteristics['brand'].append(pattern)
    
    # Материал (пластик, металл, керамика)
    material_patterns = [
        r'ПЛАСТИК', r'МЕТАЛЛ', r'КЕРАМИК', r'СТЕКЛО', 
        r'ПОЛИКАРБОНАТ', r'АБС', r'ТЕРМОПЛАСТ'
    ]
    for pattern in material_patterns:
        if re.search(pattern, name_upper):
            characteristics['material'].append(pattern)
    
    # Тип подключения (винтовое, быстрозажимное)
    connection_patterns = [
        r'ВИНТОВ', r'ЗАЖИМН', r'БЫСТРОЗАЖИМ', r'ПРУЖИН', 
        r'БОЛТОВ', r'РЕЗЬБОВ'
    ]
    connection_mapping = {
        'ВИНТОВ': 'винтовое',
        'ЗАЖИМН': 'зажимное',
        'БЫСТРОЗАЖИМ': 'быстрозажимное',
        'ПРУЖИН': 'пружинное',
        'БОЛТОВ': 'болтовое',
        'РЕЗЬБОВ': 'резьбовое'
    }
    for pattern, description in connection_mapping.items():
        if re.search(pattern, name_upper):
            characteristics['connection'].append(description)
    
    # Убираем дубликаты
    for key in characteristics:
        characteristics[key] = list(set(characteristics[key]))
    
    return characteristics

def extract_characteristics_from_products(products: list) -> dict:
    """Извлекает все уникальные характеристики из списка товаров"""
    all_characteristics = {
        'amperage': set(),
        'voltage': set(),
        'color': set(),
        'keys': set(),
        'places': set(),
        'protection': set(),
        'power': set(),
        'size': set(),
        'modules': set(),
        'series': set(),
        'brand': set(),
        'material': set(),
        'connection': set(),
        'poles': set()
    }
    
    for product in products:
        name = product.get('наименование', '')
        chars = parse_product_characteristics(name)
        
        for key, values in chars.items():
            all_characteristics[key].update(values)
    
    # Конвертируем в список и сортируем, показываем только значимые
    result = {}
    for key, values in all_characteristics.items():
        if values and len(values) <= 20:  # Ограничиваем количество вариантов
            sorted_values = sorted(list(values))
            if len(sorted_values) >= 2:  # Показываем только если есть варианты для фильтрации
                result[key] = sorted_values
    
    return result

def filter_products_by_characteristic(products: list, char_type: str, char_value: str) -> list:
    """Фильтрует товары по характеристике"""
    filtered_products = []
    
    for product in products:
        name = product.get('наименование', '')
        chars = parse_product_characteristics(name)
        
        if char_value in chars.get(char_type, []):
            filtered_products.append(product)
    
    return filtered_products

# ✅ КЛАСС ДЛЯ РАБОТЫ С DANYE.xlsx (без изменений)
class ProductSearchSystem:
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.df = None
        self.load_data()
    
    def load_data(self):
        try:
            self.df = pd.read_excel(self.file_path, sheet_name=0)
            print(f"✅ DANYE.xlsx загружен: {len(self.df)} строк")
        except Exception as e:
            print(f"❌ Ошибка загрузки DANYE.xlsx: {e}")
            self.df = None
    
    def search_products(self, query: str):
        if self.df is None:
            return {"message": "Данные не загружены", "total_found": 0}
        
        try:
            query_lower = query.lower().strip()
            search_columns = ['Номенклатура', 'Артикул', 'Категория товара', 'Категория', 'Группа', 'Подгруппа', 'Подподгруппа']
            
            mask = pd.Series([False] * len(self.df))
            for col in search_columns:
                if col in self.df.columns:
                    mask |= self.df[col].astype(str).str.lower().str.contains(query_lower, na=False, regex=False)
            
            results_df = self.df[mask]
            if results_df.empty:
                return {"message": f"По запросу '{query}' ничего не найдено", "total_found": 0}
            
            results = {"total_found": len(results_df), "товары": []}
            
            for _, row in results_df.head(100).iterrows():  # Увеличили до 100 для лучшего анализа характеристик
                product = {
                    "артикул": row.get('Артикул', ''),
                    "наименование": row.get('Номенклатура', ''),
                    "категория_товара": row.get('Категория товара', ''),
                    "подподгруппа": row.get('Подподгруппа', ''),
                    "подгруппа": row.get('Подгруппа', '')
                }
                results["товары"].append(product)
            
            # Иерархия: категория товара → подподгруппа → подгруппа
            if 'Категория товара' in results_df.columns:
                categories = results_df['Категория товара'].value_counts().head(15)
                results["категории_товаров"] = [
                    {"название": cat, "количество": count} 
                    for cat, count in categories.items() if pd.notna(cat)
                ]
            
            return results
        except Exception as e:
            return {"message": f"Ошибка поиска: {e}", "total_found": 0}
    
    def filter_products_cumulative(self, original_query: str, filter_type: str, filter_value: str, previous_filters: dict = None):
        """Накопительная фильтрация с учетом предыдущих фильтров и исходного запроса"""
        if self.df is None:
            return {"message": "Данные не загружены", "total_found": 0}
        
        try:
            print(f"🔍 Накопительная фильтрация: запрос='{original_query}', тип='{filter_type}', значение='{filter_value}'")
            print(f"🔍 Предыдущие фильтры: {previous_filters}")
            
            # Начинаем с исходного поиска по запросу
            query_lower = original_query.lower().strip()
            search_columns = ['Номенклатура', 'Артикул', 'Категория товара', 'Категория', 'Группа', 'Подгруппа', 'Подподгруппа']
            
            mask = pd.Series([False] * len(self.df))
            for col in search_columns:
                if col in self.df.columns:
                    mask |= self.df[col].astype(str).str.lower().str.contains(query_lower, na=False, regex=False)
            
            filtered_df = self.df[mask]
            print(f"🔍 После поиска по запросу: {len(filtered_df)} товаров")
            
            # Применяем предыдущие фильтры
            if previous_filters:
                filter_mapping = {
                    "категория_товара": "Категория товара",
                    "подподгруппа": "Подподгруппа", 
                    "подгруппа": "Подгруппа"
                }
                
                for prev_filter_type, prev_filter_value in previous_filters.items():
                    column = filter_mapping.get(prev_filter_type)
                    if column and column in filtered_df.columns:
                        before_count = len(filtered_df)
                        filtered_df = filtered_df[filtered_df[column].astype(str).str.lower() == prev_filter_value.lower()]
                        print(f"🔍 После фильтра {prev_filter_type}='{prev_filter_value}': {len(filtered_df)} товаров (было {before_count})")
            
            # Применяем текущий фильтр
            filter_mapping = {
                "категория_товара": "Категория товара",
                "подподгруппа": "Подподгруппа",
                "подгруппа": "Подгруппа"
            }
            
            column = filter_mapping.get(filter_type)
            if column and column in filtered_df.columns:
                before_count = len(filtered_df)
                filtered_df = filtered_df[filtered_df[column].astype(str).str.lower() == filter_value.lower()]
                print(f"🔍 После текущего фильтра {filter_type}='{filter_value}': {len(filtered_df)} товаров (было {before_count})")
            
            if filtered_df.empty:
                return {
                    "message": f"❌ Товары не найдены для фильтра '{filter_value}'\n\nПопробуйте выбрать другой фильтр или вернуться к поиску.", 
                    "total_found": 0,
                    "empty_filter": True
                }
            
            results = {"total_found": len(filtered_df), "товары": []}
            
            for _, row in filtered_df.head(100).iterrows():
                product = {
                    "артикул": row.get('Артикул', ''),
                    "наименование": row.get('Номенклатура', ''),
                    "категория_товара": row.get('Категория товара', ''),
                    "подподгруппа": row.get('Подподгруппа', ''),
                    "подгруппа": row.get('Подгруппа', '')
                }
                results["товары"].append(product)
            
            # Следующий уровень фильтрации
            if filter_type == "категория_товара" and 'Подподгруппа' in filtered_df.columns:
                subsubgroups = filtered_df['Подподгруппа'].value_counts().head(15)
                results["подподгруппы"] = [
                    {"название": subgroup, "количество": count}
                    for subgroup, count in subsubgroups.items() if pd.notna(subgroup)
                ]
            elif filter_type == "подподгруппа" and 'Подгруппа' in filtered_df.columns:
                subgroups = filtered_df['Подгруппа'].value_counts().head(15)
                results["подгруппы"] = [
                    {"название": subgroup, "количество": count}
                    for subgroup, count in subgroups.items() if pd.notna(subgroup)
                ]
            
            print(f"✅ Итоговый результат: {results['total_found']} товаров")
            return results
        except Exception as e:
            print(f"❌ Ошибка накопительной фильтрации: {e}")
            return {"message": f"Ошибка накопительной фильтрации: {e}", "total_found": 0}

# ✅ Загрузка файлов (без изменений)
def load_files():
    global classifier_df, price_df, srtf_df, product_search_system
    
    try:
        print("Загружаем классификатор...")
        classifier_df = pd.read_excel(CLASSIFIER_PATH, sheet_name=CLASSIFIER_SHEET, engine="openpyxl")
        print(f"Классификатор загружен: {len(classifier_df)} строк")
        
        print("Ищем последний прайс...")
        latest_price = find_latest_price()
        if latest_price:
            price_df = pd.read_excel(latest_price, sheet_name="Прайс", engine="openpyxl", skiprows=6)
            print(f"Прайс загружен: {len(price_df)} строк")
        
        print("Загружаем SRTF...")
        srtf_df = pd.read_excel(SRTF_PATH, sheet_name=SRTF_SHEET, engine="openpyxl")
        print(f"SRTF загружен: {len(srtf_df)} строк")
        
        # Инициализируем систему поиска DANYE
        print("Инициализируем систему поиска DANYE...")
        product_search_system = ProductSearchSystem(DANYE_PATH)
        
    except Exception as e:
        print(f"Общая ошибка при загрузке файлов: {str(e)}")

def find_latest_price():
    files = glob.glob(os.path.join(PRICE_FOLDER, "Базовый прайс-лист IEK GROUP от *.xlsm"))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    return max(files, key=os.path.getctime) if files else None

# ✅ ОСНОВНЫЕ ФУНКЦИИ ПОИСКА (обновленные)
def search_products_danye(query, filter_type=None, filter_value=None, previous_filters=None):
    """Поиск товаров в системе DANYE с поддержкой накопительной фильтрации"""
    if product_search_system is None:
        return {"message": "Система поиска не инициализирована", "total_found": 0}
    
    try:
        if filter_type and filter_value:
            # Применяем накопительную фильтрацию
            return product_search_system.filter_products_cumulative(query, filter_type, filter_value, previous_filters)
        else:
            return product_search_system.search_products(query)
    except Exception as e:
        return {"message": f"Ошибка поиска: {str(e)}", "total_found": 0}

# Остальные функции без изменений
def get_info_from_classifier(artikul: str):
    if classifier_df is None:
        return "Классификатор не загружен", "Не найдена"
    row = classifier_df[classifier_df["Артикул"].astype(str).str.strip().str.upper() == artikul.upper()]
    if not row.empty:
        name = row.iloc[0]["Номенклатура"]
        subgroup = row.iloc[0]["Подгруппа"]
        return name, subgroup
    return "Не найдено", "Не найдена"

def get_price_from_latest_price(artikul: str):
    if price_df is None:
        return "Прайс не загружен"
    row = price_df[price_df["Артикул"].astype(str).str.strip().str.upper() == artikul.upper()]
    if not row.empty:
        price = row.iloc[0]["Базовая Цена, тенге с НДС"]
        return f"{price} тенге"
    return "Нет в прайсе"

def get_stock(artikul: str):
    try:
        files = glob.glob(os.path.join(FOLDER_PATH, "*.xlsx"))
        files = [f for f in files if not os.path.basename(f).startswith("~$")]
        latest_file = max(files, key=os.path.getctime) if files else None
        if not latest_file:
            return "Файл остатков не найден"

        df = pd.read_excel(latest_file, sheet_name="4pypot", engine="openpyxl")
        df.columns = [col.strip() for col in df.columns]

        result = df[df["Артикул"].astype(str).str.upper() == artikul.upper()]
        if result.empty:
            return "Остатки не найдены"

        if "Доступно" in result.columns:
            qty = result["Доступно"].sum()
            return f"{artikul}: {qty}"
        else:
            return "Колонка 'Доступно' не найдена"
    except Exception as e:
        return f"Ошибка остатков: {e}"

def get_brand_and_cert(artikul: str):
    if srtf_df is None:
        return "SRTF не загружен", "Сертификат отсутствует"
    
    row = srtf_df[srtf_df.iloc[:, 1].astype(str).str.strip().str.upper() == artikul.upper()]
    if not row.empty:
        brand = row.iloc[0, 0]
        cert_raw = row.iloc[0, 3] if pd.notna(row.iloc[0, 3]) else "Сертификат отсутствует"
        cert = str(cert_raw).replace("\n", "\n\n")
        return brand, cert
    return "Бренд не найден", "Сертификат отсутствует"

def get_analogs(artikul: str):
    """Поиск аналогов товара"""
    if price_df is None:
        return []
    
    try:
        # Ищем товар по артикулу
        row = price_df[price_df["Артикул"].astype(str).str.strip().str.upper() == artikul.upper()]
        if row.empty:
            return []
        
        # Пробуем найти аналоги в разных возможных колонках
        analog_columns = []
        
        # Проверяем колонку по индексу 19 (T-колонка)
        if len(price_df.columns) > 19:
            analog_columns.append(19)
        
        # Проверяем колонки по названиям
        for col_name in ['Аналоги', 'Analogs', 'Замена', 'Заменители']:
            if col_name in price_df.columns:
                analog_columns.append(col_name)
        
        # Ищем аналоги в найденных колонках
        for col in analog_columns:
            try:
                analogs_str = row.iloc[0, col] if isinstance(col, int) else row.iloc[0][col]
                if pd.notna(analogs_str) and str(analogs_str).strip():
                    # Разделяем по разным разделителям
                    separators = [';', ',', '|', '\n']
                    analogs = [str(analogs_str)]
                    
                    for sep in separators:
                        new_analogs = []
                        for analog in analogs:
                            new_analogs.extend([a.strip() for a in analog.split(sep)])
                        analogs = new_analogs
                    
                    # Фильтруем пустые и исходный артикул
                    analogs = [a for a in analogs if a and a.upper() != artikul.upper()]
                    if analogs:
                        return analogs[:10]  # Максимум 10 аналогов
            except:
                continue
        
        # Если аналоги не найдены, ищем товары той же подгруппы
        if classifier_df is not None:
            try:
                orig_row = classifier_df[classifier_df["Артикул"].astype(str).str.strip().str.upper() == artikul.upper()]
                if not orig_row.empty:
                    subgroup = orig_row.iloc[0]["Подгруппа"]
                    similar = classifier_df[
                        (classifier_df["Подгруппа"] == subgroup) & 
                        (classifier_df["Артикул"].astype(str).str.strip().str.upper() != artikul.upper())
                    ]["Артикул"].head(5).tolist()
                    return similar
            except:
                pass
        
        return []
        
    except Exception as e:
        print(f"Ошибка поиска аналогов для {artikul}: {e}")
        return []

# ✅ TELEGRAM BOT HANDLERS (обновленные)

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    welcome_text = """
🤖 Добро пожаловать в систему поиска товаров!

📋 Доступные функции:
• Поиск товаров по названию или артикулу
• Фильтрация по характеристикам (ампераж, цвет, напряжение)
• Поиск по наименованию и подгруппам
• Получение информации о ценах и остатках
• Поиск аналогов товаров

💡 Как использовать:
Просто отправьте название товара или артикул, а я найду подходящие варианты и предложу фильтры по характеристикам!

🔍 Примеры запросов:
• выключатель
• розетка с заземлением
• автоматический выключатель
• светильник
• Артикул товара (например: VYK10-16-101-M)
"""
    await update.message.reply_text(welcome_text, reply_markup=main_menu)

async def reload_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("🔄 Перезагружаю файлы данных...")
    load_files()
    await update.message.reply_text("✅ Файлы успешно перезагружены!")

async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    print(f"📨 Получено сообщение: '{text}' от пользователя {update.effective_user.id}")
    
    if text == "📦 Найти артикул":
        print("🔍 Обрабатываем запрос 'Найти артикул'")
        await update.message.reply_text("Введите артикул для поиска:")
        context.user_data['waiting_for'] = 'article'
        return
    elif text == "🔍 Поиск по названию":
        print("🔍 Обрабатываем запрос 'Поиск по названию'")
        await update.message.reply_text("Введите название товара для поиска:")
        context.user_data['waiting_for'] = 'name'
        return
    elif text == "🔄 Подобрать аналоги":
        print("🔍 Обрабатываем запрос 'Подобрать аналоги'")
        await update.message.reply_text("Введите артикул для поиска аналогов:")
        context.user_data['waiting_for'] = 'analogs'
        return
    elif text == "ℹ️ Помощь":
        print("🔍 Обрабатываем запрос 'Помощь'")
        help_text = """
🔍 Помощь по использованию бота:

📦 Найти артикул - поиск информации по конкретному артикулу
🔍 Поиск по названию - поиск товаров по части названия с фильтрацией по характеристикам
🔄 Подобрать аналоги - поиск аналогов для артикула

🎯 Фильтрация по характеристикам:
После поиска товаров вы увидите кнопки для фильтрации по:
• Ампераж (16A, 25A, 32A)
• Напряжение (220В, 380В)
• Цвет (белый, черный, серый)
• Количество клавиш (1-кл., 2-кл.)
• Степень защиты (IP20, IP44)
• И другие характеристики

Вы также можете просто написать название товара или артикул.
"""
        await update.message.reply_text(help_text)
        return
    
    # Обработка поиска
    waiting_for = context.user_data.get('waiting_for')
    print(f"🔍 Состояние waiting_for: {waiting_for}")
    
    if waiting_for == 'article':
        print(f"🔍 Поиск по артикулу: {text}")
        await handle_article_search(update, context, text)
    elif waiting_for == 'analogs':
        print(f"🔍 Поиск аналогов для: {text}")
        await handle_analogs_search(update, context, text)
    else:
        print(f"🔍 Поиск по названию: {text}")
        await handle_name_search(update, context, text)
    
    context.user_data.pop('waiting_for', None)

async def handle_article_search(update, context, artikul):
    try:
        # Для поиска артикула используем ТОЛЬКО классификатор (как было изначально)
        name, subgroup = get_info_from_classifier(artikul)
        price = get_price_from_latest_price(artikul)
        stock = get_stock(artikul)
        brand, cert = get_brand_and_cert(artikul)
        
        result = f"""
📦 Информация по артикулу: {artikul}

📝 Наименование: {name}
🏷️ Подгруппа: {subgroup}
🏢 Бренд: {brand}
💰 Цена: {price}
📊 Остатки: {stock}

📜 Сертификат:
{cert}
"""
        
        # Добавляем кнопки для дальнейших действий
        keyboard = [
            [InlineKeyboardButton("🔄 Найти аналоги", callback_data=f"analogs_{artikul}")],
            [InlineKeyboardButton("🔍 Поиск по названию", callback_data="new_search")]
        ]
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text(result, reply_markup=reply_markup)
        
    except Exception as e:
        print(f"❌ Ошибка в handle_article_search: {str(e)}")
        await update.message.reply_text(f"Ошибка при поиске артикула: {str(e)}")

async def handle_analogs_search(update, context, artikul):
    try:
        print(f"🔍 Поиск аналогов для артикула: {artikul}")
        analogs = get_analogs(artikul)
        
        if analogs:
            message = f"🔄 Аналоги для {artikul}:\n\n"
            keyboard = []
            
            # Добавляем кнопки для каждого аналога
            for analog in analogs[:10]:
                keyboard.append([InlineKeyboardButton(
                    f"📦 {analog}", 
                    callback_data=f"product_{analog}"
                )])
            
            # Кнопка для подбора новых аналогов
            keyboard.append([InlineKeyboardButton(
                "🔄 Подобрать аналоги", 
                callback_data="new_analogs_search"
            )])
            
            reply_markup = InlineKeyboardMarkup(keyboard)
            await update.message.reply_text(message, reply_markup=reply_markup)
            
        else:
            message = f"❌ Аналоги для {artikul} не найдены\n\n"
            message += "Попробуйте:\n"
            message += "• Проверить правильность артикула\n"
            message += "• Поиск по названию товара\n"
            message += "• Поиск в той же категории"
            
            keyboard = [[InlineKeyboardButton(
                "🔍 Поиск по названию", 
                callback_data="search_by_name"
            )]]
            
            reply_markup = InlineKeyboardMarkup(keyboard)
            await update.message.reply_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        print(f"❌ Ошибка в handle_analogs_search: {str(e)}")
        await update.message.reply_text(f"Ошибка при поиске аналогов: {str(e)}")

async def handle_name_search(update, context, query):
    try:
        print(f"🔍 Начинаем поиск по названию: '{query}'")
        context.user_data.pop('search_results', None)
        context.user_data.pop('current_filter', None)
        context.user_data.pop('characteristics_filters', None)  # Очищаем фильтры по характеристикам
        
        print("🔍 Вызываем search_products_danye...")
        results = search_products_danye(query)
        print(f"🔍 Получены результаты: {results.get('total_found', 0)} товаров")
        
        if results.get('total_found', 0) == 0:
            print(f"❌ Товары не найдены: {results.get('message', 'Товары не найдены')}")
            await update.message.reply_text(results.get('message', 'Товары не найдены'))
            return
        
        context.user_data['search_results'] = results
        context.user_data['original_query'] = query
        
        print("🔍 Показываем результаты поиска...")
        await show_search_results_with_characteristics(update, context, results)
        print("✅ Результаты поиска отправлены")
        
    except Exception as e:
        print(f"❌ Ошибка в handle_name_search: {str(e)}")
        await update.message.reply_text(f"Ошибка при поиске: {str(e)}")

async def show_search_results_with_characteristics(update, context, results):
    """Показ результатов поиска с фильтрацией по характеристикам"""
    try:
        total = results.get('total_found', 0)
        products = results.get('товары', [])
        
        message = f"🔍 Найдено товаров: {total}\n\n"
        
        # Извлекаем характеристики из найденных товаров
        characteristics = extract_characteristics_from_products(products)
        
        keyboard = []
        
        # Очищаем все старые маппинги
        context.user_data.pop('category_mapping', None)
        context.user_data.pop('subgroup_mapping', None)
        context.user_data.pop('group_mapping', None)
        context.user_data.pop('char_mapping', None)
        
        # Если найдены характеристики, показываем их как фильтры
        if characteristics:
            message += "🎯 Фильтрация по характеристикам:\n\n"
            
            # Создаем маппинг для характеристик
            context.user_data['char_mapping'] = {}
            char_index = 0
            
            # Показываем наиболее популярные характеристики
            priority_chars = ['amperage', 'voltage', 'color', 'keys', 'places', 'protection']
            
            for char_type in priority_chars:
                if char_type in characteristics:
                    char_name = {
                        'amperage': '⚡ Ампераж',
                        'voltage': '🔌 Напряжение', 
                        'color': '🎨 Цвет',
                        'keys': '🔘 Клавиши',
                        'places': '📍 Места',
                        'protection': '🛡️ Защита'
                    }.get(char_type, char_type)
                    
                    values = characteristics[char_type][:6]  # Максимум 6 значений на строку
                    
                    # Группируем по 2-3 кнопки в строку
                    for i in range(0, len(values), 2):
                        row = []
                        for value in values[i:i+2]:
                            button_text = f"{char_name}: {value}"
                            callback_data = f"char_{char_index}"
                            row.append(InlineKeyboardButton(button_text, callback_data=callback_data))
                            
                            # Сохраняем маппинг
                            context.user_data['char_mapping'][str(char_index)] = {
                                'type': char_type,
                                'value': value
                            }
                            char_index += 1
                        
                        keyboard.append(row)
        
        # Если характеристик мало или нет, показываем категории товаров
        if not characteristics and 'категории_товаров' in results and results['категории_товаров']:
            message += "📂 Выберите категорию товара:\n\n"
            
            context.user_data['category_mapping'] = {}
            
            for i, category in enumerate(results['категории_товаров'][:12]):
                cat_name = category['название']
                count = category['количество']
                button_text = f"{cat_name} ({count})"
                keyboard.append([InlineKeyboardButton(
                    button_text, 
                    callback_data=f"cat_{i}"
                )])
                context.user_data['category_mapping'][str(i)] = cat_name
        
        # Добавляем кнопку "Показать все товары" если товаров не слишком много
        if 10 <= total <= 50:
            keyboard.append([InlineKeyboardButton(
                f"📋 Показать все товары ({total})", 
                callback_data="show_all_products"
            )])
        elif total > 50:
            keyboard.append([InlineKeyboardButton(
                f"📋 Показать первые 20 товаров", 
                callback_data="show_products_page_0"
            )])
        
        if not keyboard:
            message += "❌ Товары не найдены"
            keyboard.append([InlineKeyboardButton("🔄 Новый поиск", callback_data="new_search")])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.message.reply_text(f"Ошибка при показе результатов: {str(e)}")

async def show_search_results_edit_with_characteristics(update, context, results):
    """Версия для редактирования существующего сообщения"""
    try:
        total = results.get('total_found', 0)
        products = results.get('товары', [])
        
        message = f"🔍 Найдено товаров: {total}\n\n"
        
        # Извлекаем характеристики из найденных товаров
        characteristics = extract_characteristics_from_products(products)
        
        keyboard = []
        
        # ОЧИЩАЕМ все старые маппинги при возврате к результатам поиска
        context.user_data.pop('category_mapping', None)
        context.user_data.pop('subgroup_mapping', None)
        context.user_data.pop('group_mapping', None)
        context.user_data.pop('char_mapping', None)
        
        # Если найдены характеристики, показываем их как фильтры
        if characteristics:
            message += "🎯 Фильтрация по характеристикам:\n\n"
            
            # Создаем новые маппинги для характеристик
            context.user_data['char_mapping'] = {}
            char_index = 0
            
            # Показываем наиболее популярные характеристики
            priority_chars = ['amperage', 'voltage', 'color', 'keys', 'places', 'protection']
            
            for char_type in priority_chars:
                if char_type in characteristics:
                    char_name = {
                        'amperage': '⚡ Ампераж',
                        'voltage': '🔌 Напряжение', 
                        'color': '🎨 Цвет',
                        'keys': '🔘 Клавиши',
                        'places': '📍 Места',
                        'protection': '🛡️ Защита'
                    }.get(char_type, char_type)
                    
                    values = characteristics[char_type][:6]  # Максимум 6 значений
                    
                    # Группируем по 2 кнопки в строку
                    for i in range(0, len(values), 2):
                        row = []
                        for value in values[i:i+2]:
                            button_text = f"{char_name}: {value}"
                            callback_data = f"char_{char_index}"
                            row.append(InlineKeyboardButton(button_text, callback_data=callback_data))
                            
                            # Сохраняем маппинг
                            context.user_data['char_mapping'][str(char_index)] = {
                                'type': char_type,
                                'value': value
                            }
                            char_index += 1
                        
                        keyboard.append(row)
        
        # Если характеристик мало, показываем категории товаров
        if not characteristics and 'категории_товаров' in results and results['категории_товаров']:
            message += "📂 Выберите категорию товара:\n\n"
            
            context.user_data['category_mapping'] = {}
            
            for i, category in enumerate(results['категории_товаров'][:12]):
                cat_name = category['название']
                count = category['количество']
                button_text = f"{cat_name} ({count})"
                keyboard.append([InlineKeyboardButton(
                    button_text, 
                    callback_data=f"cat_{i}"
                )])
                context.user_data['category_mapping'][str(i)] = cat_name
        
        # Добавляем кнопку "Показать все товары"
        if 10 <= total <= 50:
            keyboard.append([InlineKeyboardButton(
                f"📋 Показать все товары ({total})", 
                callback_data="show_all_products"
            )])
        elif total > 50:
            keyboard.append([InlineKeyboardButton(
                f"📋 Показать первые 20 товаров", 
                callback_data="show_products_page_0"
            )])
        
        if not keyboard:
            message += "❌ Товары не найдены"
            keyboard.append([InlineKeyboardButton("🔄 Новый поиск", callback_data="new_search")])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка при показе результатов: {str(e)}")

async def show_products_page(update, context, results, page=0):
    """Показ страницы товаров с пагинацией"""
    try:
        products = results.get('товары', [])
        total_products = len(products)
        per_page = 10
        start_idx = page * per_page
        end_idx = start_idx + per_page
        
        if start_idx >= total_products:
            await update.callback_query.answer("Больше товаров нет")
            return
        
        page_products = products[start_idx:end_idx]
        
        message = f"📦 Товары (страница {page + 1}):\n"
        message += f"Показано {start_idx + 1}-{min(end_idx, total_products)} из {total_products}\n\n"
        
        keyboard = []
        
        # Добавляем кнопки товаров
        for product in page_products:
            name = product.get('наименование', 'Н/Д')
            artikul = product.get('артикул', 'Н/Д')
            
            button_name = name[:45] + "..." if len(name) > 45 else name
            keyboard.append([InlineKeyboardButton(
                button_name, 
                callback_data=f"product_{artikul}"
            )])
        
        # Кнопки навигации
        nav_buttons = []
        if page > 0:
            nav_buttons.append(InlineKeyboardButton(
                "⬅️ Назад", 
                callback_data=f"show_products_page_{page-1}"
            ))
        
        if end_idx < total_products:
            nav_buttons.append(InlineKeyboardButton(
                "➡️ Далее", 
                callback_data=f"show_products_page_{page+1}"
            ))
        
        if nav_buttons:
            keyboard.append(nav_buttons)
        
        # Кнопка "К результатам поиска"
        keyboard.append([InlineKeyboardButton("🔙 К результатам поиска", callback_data="back_to_search")])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка пагинации: {str(e)}")

async def button_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    
    try:
        data = query.data
        
        # Обработка фильтрации по характеристикам
        if data.startswith("char_"):
            char_index = data.replace("char_", "")
            char_mapping = context.user_data.get('char_mapping', {})
            
            if char_index in char_mapping:
                char_info = char_mapping[char_index]
                char_type = char_info['type']
                char_value = char_info['value']
                
                # Получаем текущие результаты поиска
                current_results = context.user_data.get('search_results', {})
                products = current_results.get('товары', [])
                
                # Фильтруем товары по характеристике
                filtered_products = filter_products_by_characteristic(products, char_type, char_value)
                
                if filtered_products:
                    # Сохраняем фильтр по характеристикам
                    if 'characteristics_filters' not in context.user_data:
                        context.user_data['characteristics_filters'] = {}
                    context.user_data['characteristics_filters'][char_type] = char_value
                    
                    # Создаем новые результаты с отфильтрованными товарами
                    filtered_results = {
                        'total_found': len(filtered_products),
                        'товары': filtered_products
                    }
                    
                    context.user_data['search_results'] = filtered_results
                    await show_filtered_products_by_characteristic(update, context, filtered_results, char_type, char_value)
                else:
                    await query.answer(f"Нет товаров с характеристикой: {char_value}")
            else:
                await query.answer("Ошибка: характеристика не найдена")
        
        elif data.startswith("cat_"):
            # Обработка выбора категории по индексу (существующий код)
            category_index = data.replace("cat_", "")
            category_mapping = context.user_data.get('category_mapping', {})
            
            if category_index in category_mapping:
                filter_value = category_mapping[category_index]
                filter_type = "категория_товара"
                
                original_query = context.user_data.get('original_query', '')
                
                # ОЧИЩАЕМ предыдущие фильтры при выборе новой категории
                context.user_data['applied_filters'] = {}
                
                # Добавляем только текущий фильтр
                context.user_data['applied_filters'][filter_type] = filter_value
                
                results = search_products_danye(original_query, filter_type, filter_value, None)
                context.user_data['search_results'] = results
                context.user_data['current_filter'] = {'type': filter_type, 'value': filter_value}
                
                await show_filtered_results(update, context, results, filter_type, filter_value)
            else:
                await query.answer("Ошибка: категория не найдена")
        
        elif data.startswith("sub_"):
            # Обработка выбора подподгруппы по индексу (существующий код)
            subgroup_index = data.replace("sub_", "")
            subgroup_mapping = context.user_data.get('subgroup_mapping', {})
            
            if subgroup_index in subgroup_mapping:
                filter_value = subgroup_mapping[subgroup_index]
                filter_type = "подподгруппа"
                
                original_query = context.user_data.get('original_query', '')
                
                # Получаем только фильтр категории товара (предыдущий уровень)
                applied_filters = context.user_data.get('applied_filters', {})
                previous_filters = {}
                if 'категория_товара' in applied_filters:
                    previous_filters['категория_товара'] = applied_filters['категория_товара']
                
                # Добавляем текущий фильтр
                context.user_data['applied_filters'][filter_type] = filter_value
                
                results = search_products_danye(original_query, filter_type, filter_value, previous_filters)
                context.user_data['search_results'] = results
                context.user_data['current_filter'] = {'type': filter_type, 'value': filter_value}
                
                await show_filtered_results(update, context, results, filter_type, filter_value)
            else:
                await query.answer("Ошибка: подподгруппа не найдена")
        
        elif data.startswith("grp_"):
            # Обработка выбора подгруппы по индексу (существующий код)
            group_index = data.replace("grp_", "")
            group_mapping = context.user_data.get('group_mapping', {})
            
            if group_index in group_mapping:
                filter_value = group_mapping[group_index]
                filter_type = "подгруппа"
                
                original_query = context.user_data.get('original_query', '')
                
                # Получаем только фильтры предыдущих уровней (категория товара + подподгруппа)
                applied_filters = context.user_data.get('applied_filters', {})
                previous_filters = {}
                if 'категория_товара' in applied_filters:
                    previous_filters['категория_товара'] = applied_filters['категория_товара']
                if 'подподгруппа' in applied_filters:
                    previous_filters['подподгруппа'] = applied_filters['подподгруппа']
                
                # Добавляем текущий фильтр
                context.user_data['applied_filters'][filter_type] = filter_value
                
                results = search_products_danye(original_query, filter_type, filter_value, previous_filters)
                context.user_data['search_results'] = results
                context.user_data['current_filter'] = {'type': filter_type, 'value': filter_value}
                
                await show_filtered_results(update, context, results, filter_type, filter_value)
            else:
                await query.answer("Ошибка: подгруппа не найдена")
        
        elif data.startswith("product_"):
            artikul = data.replace("product_", "")
            await show_product_info(update, context, artikul)
        
        elif data == "show_all_products":
            results = context.user_data.get('search_results', {})
            await show_all_products(update, context, results)
        
        elif data.startswith("show_products_page_"):
            page = int(data.replace("show_products_page_", ""))
            results = context.user_data.get('search_results', {})
            await show_products_page(update, context, results, page)
        
        elif data == "back_to_search":
            # Возвращаемся к исходным результатам поиска
            original_query = context.user_data.get('original_query', '')
            if original_query:
                # Очищаем все фильтры и маппинги
                context.user_data.pop('current_filter', None)
                context.user_data.pop('applied_filters', None)
                context.user_data.pop('characteristics_filters', None)
                context.user_data.pop('category_mapping', None)
                context.user_data.pop('subgroup_mapping', None)
                context.user_data.pop('group_mapping', None)
                context.user_data.pop('char_mapping', None)
                
                # Выполняем новый поиск без фильтров
                results = search_products_danye(original_query)
                context.user_data['search_results'] = results
                await show_search_results_edit_with_characteristics(update, context, results)
            else:
                await query.answer("Начните новый поиск")
        
        elif data == "new_search":
            # Полностью очищаем данные и предлагаем новый поиск
            context.user_data.clear()
            message = "🔍 Введите новый поисковый запрос:\n\n"
            message += "Примеры:\n"
            message += "• автоматический выключатель\n"
            message += "• розетка с заземлением\n"
            message += "• выключатель света\n"
            message += "• светильник"
            
            await query.edit_message_text(message)
            await query.answer("Введите новый запрос")
        
        elif data == "back_to_results":
            # Возвращаемся к результатам поиска (аналогично back_to_search)
            original_query = context.user_data.get('original_query', '')
            if original_query:
                # Очищаем все фильтры и маппинги
                context.user_data.pop('current_filter', None)
                context.user_data.pop('applied_filters', None)
                context.user_data.pop('characteristics_filters', None)
                context.user_data.pop('category_mapping', None)
                context.user_data.pop('subgroup_mapping', None)
                context.user_data.pop('group_mapping', None)
                context.user_data.pop('char_mapping', None)
                
                # Выполняем новый поиск без фильтров
                results = search_products_danye(original_query)
                context.user_data['search_results'] = results
                await show_search_results_edit_with_characteristics(update, context, results)
            else:
                await query.answer("Начните новый поиск")
        
        elif data.startswith("analogs_"):
            # Обработка поиска аналогов для конкретного артикула
            artikul = data.replace("analogs_", "")
            print(f"🔍 Поиск аналогов для артикула: {artikul}")
            
            analogs = get_analogs(artikul)
            
            if analogs:
                message = f"🔄 Аналоги для {artikul}:\n\n"
                keyboard = []
                
                # Добавляем кнопки для каждого аналога
                for analog in analogs[:10]:
                    keyboard.append([InlineKeyboardButton(
                        f"📦 {analog}", 
                        callback_data=f"product_{analog}"
                    )])
                
                # Кнопка для возврата
                keyboard.append([InlineKeyboardButton(
                    "🔙 Назад", 
                    callback_data="back_to_results"
                )])
                
                reply_markup = InlineKeyboardMarkup(keyboard)
                await query.edit_message_text(message, reply_markup=reply_markup)
                
            else:
                message = f"❌ Аналоги для {artikul} не найдены\n\n"
                message += "Попробуйте:\n"
                message += "• Проверить правильность артикула\n"
                message += "• Поиск по названию товара\n"
                message += "• Поиск в той же категории"
                
                keyboard = [
                    [InlineKeyboardButton("🔙 Назад", callback_data="back_to_results")],
                    [InlineKeyboardButton("🔍 Поиск по названию", callback_data="new_search")]
                ]
                
                reply_markup = InlineKeyboardMarkup(keyboard)
                await query.edit_message_text(message, reply_markup=reply_markup)
    
    except Exception as e:
        await query.answer(f"Ошибка: {str(e)}")

async def show_filtered_products_by_characteristic(update, context, results, char_type, char_value):
    """Показ товаров, отфильтрованных по характеристике"""
    try:
        total = results.get('total_found', 0)
        products = results.get('товары', [])
        
        char_name_map = {
            'amperage': 'Ампераж',
            'voltage': 'Напряжение',
            'color': 'Цвет',
            'keys': 'Клавиши',
            'places': 'Места',
            'protection': 'Защита',
            'power': 'Мощность',
            'poles': 'Полюса'
        }
        
        char_display_name = char_name_map.get(char_type, char_type)
        
        message = f"🎯 Фильтр: {char_display_name} = {char_value}\n"
        message += f"Найдено: {total} товаров\n\n"
        
        keyboard = []
        
        # Извлекаем характеристики из отфильтрованных товаров для дополнительной фильтрации
        characteristics = extract_characteristics_from_products(products)
        
        # Убираем уже примененную характеристику
        if char_type in characteristics:
            del characteristics[char_type]
        
        # Показываем дополнительные фильтры если есть
        if characteristics:
            message += "🔍 Дополнительные фильтры:\n"
            
            # Создаем новые маппинги для дополнительных характеристик
            context.user_data['char_mapping'] = {}
            char_index = 0
            
            for filter_char_type, values in characteristics.items():
                if len(values) >= 2:  # Показываем только если есть варианты
                    char_name = char_name_map.get(filter_char_type, filter_char_type)
                    
                    for value in values[:4]:  # Максимум 4 значения на характеристику
                        button_text = f"{char_name}: {value}"
                        callback_data = f"char_{char_index}"
                        keyboard.append([InlineKeyboardButton(button_text, callback_data=callback_data)])
                        
                        # Сохраняем маппинг
                        context.user_data['char_mapping'][str(char_index)] = {
                            'type': filter_char_type,
                            'value': value
                        }
                        char_index += 1
        
        # Показываем первые товары
        if total <= 10:
            message += f"📦 Найденные товары:\n"
            for i, product in enumerate(products[:10], 1):
                name = product.get('наименование', 'Н/Д')[:60]
                artikul = product.get('артикул', 'Н/Д')
                keyboard.append([InlineKeyboardButton(
                    f"{i}. {name[:45]}...", 
                    callback_data=f"product_{artikul}"
                )])
        else:
            keyboard.append([InlineKeyboardButton(
                f"📋 Показать товары ({total})", 
                callback_data="show_products_page_0"
            )])
        
        # Кнопка "Очистить фильтр"
        keyboard.append([InlineKeyboardButton(
            "🗑️ Очистить фильтр", 
            callback_data="back_to_search"
        )])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка при фильтрации: {str(e)}")

# Остальные функции остаются без изменений
async def show_filtered_results(update, context, results, filter_type, filter_value):
    try:
        total = results.get('total_found', 0)
        
        # Обработка пустых результатов
        if total == 0 or results.get('empty_filter', False):
            message = results.get('message', f"❌ Товары не найдены для фильтра '{filter_value}'")
            
            keyboard = [
                [InlineKeyboardButton("🔙 Назад к поиску", callback_data="back_to_search")],
                [InlineKeyboardButton("🔄 Новый поиск", callback_data="new_search")]
            ]
            
            reply_markup = InlineKeyboardMarkup(keyboard)
            await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
            return
        
        message = f"🔍 Фильтр: {filter_value}\nНайдено: {total} товаров\n\n"
        
        keyboard = []
        
        # Определяем следующий уровень фильтрации
        if filter_type == "категория_товара" and 'подподгруппы' in results:
            message += "📂 Выберите подподгруппу:\n\n"
            for i, subgroup in enumerate(results['подподгруппы'][:12]):
                sub_name = subgroup['название']
                count = subgroup['количество']
                button_text = f"{sub_name} ({count})"
                keyboard.append([InlineKeyboardButton(
                    button_text, 
                    callback_data=f"sub_{i}"
                )])
                # Сохраняем соответствие индекса и названия подподгруппы
                if 'subgroup_mapping' not in context.user_data:
                    context.user_data['subgroup_mapping'] = {}
                context.user_data['subgroup_mapping'][str(i)] = sub_name
        
        elif filter_type == "подподгруппа" and 'подгруппы' in results:
            message += "📂 Выберите подгруппу:\n\n"
            for i, subgroup in enumerate(results['подгруппы'][:12]):
                sub_name = subgroup['название']
                count = subgroup['количество']
                button_text = f"{sub_name} ({count})"
                keyboard.append([InlineKeyboardButton(
                    button_text, 
                    callback_data=f"grp_{i}"
                )])
                # Сохраняем соответствие индекса и названия подгруппы
                if 'group_mapping' not in context.user_data:
                    context.user_data['group_mapping'] = {}
                context.user_data['group_mapping'][str(i)] = sub_name
        
        else:
            # Показываем товары
            products = results.get('товары', [])
            message += f"📦 Найденные товары ({len(products)}):\n\n"
            
            # Показываем только первые 10 товаров в кнопках
            for i, product in enumerate(products[:10]):
                name = product.get('наименование', 'Н/Д')
                artikul = product.get('артикул', 'Н/Д')
                
                # Обрезаем длинное название для кнопки
                button_name = name[:45] + "..." if len(name) > 45 else name
                
                keyboard.append([InlineKeyboardButton(
                    button_name, 
                    callback_data=f"product_{artikul}"
                )])
            
            # Добавляем кнопку "Далее" если товаров больше 10
            if len(products) > 10:
                keyboard.append([InlineKeyboardButton(
                    f"➡️ Далее ({len(products) - 10} товаров)", 
                    callback_data="show_products_page_1"
                )])
        
        # Кнопка "Назад"
        keyboard.append([InlineKeyboardButton("🔙 Назад", callback_data="back_to_search")])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка при фильтрации: {str(e)}")

async def show_product_info(update, context, artikul):
    try:
        # Для товаров из поиска по названию используем DANYE.xlsx
        name = "Не найдено"
        subgroup = "Не найдена"
        category = "Не найдена"
        
        if product_search_system and product_search_system.df is not None:
            # Ищем артикул в DANYE.xlsx
            danye_row = product_search_system.df[
                product_search_system.df['Артикул'].astype(str).str.strip().str.upper() == artikul.upper()
            ]
            
            if not danye_row.empty:
                name = danye_row.iloc[0].get('Номенклатура', 'Не найдено')
                subgroup = danye_row.iloc[0].get('Подгруппа', 'Не найдена')
                category = danye_row.iloc[0].get('Категория товара', 'Не найдена')
                print(f"✅ Информация из DANYE для {artikul}: {name[:50]}...")
        
        # Получаем дополнительную информацию из других источников
        price = get_price_from_latest_price(artikul)
        stock = get_stock(artikul)
        brand, cert = get_brand_and_cert(artikul)
        
        # Извлекаем характеристики из названия
        characteristics = parse_product_characteristics(name)
        
        message = f"""
📦 {artikul}

📝 {name}
🏷️ Подгруппа: {subgroup}
📂 Категория: {category}
🏢 Бренд: {brand}
💰 Цена: {price}
📊 Остатки: {stock}
"""
        
        # Добавляем характеристики если найдены
        if any(characteristics.values()):
            message += "\n🎯 Характеристики:\n"
            char_names = {
                'amperage': '⚡ Ампераж',
                'voltage': '🔌 Напряжение',
                'color': '🎨 Цвет',
                'keys': '🔘 Клавиши',
                'places': '📍 Места',
                'protection': '🛡️ Защита',
                'power': '💡 Мощность',
                'poles': '🔌 Полюса'
            }
            
            for char_type, values in characteristics.items():
                if values and char_type in char_names:
                    message += f"{char_names[char_type]}: {', '.join(values)}\n"
        
        message += f"""
📜 Сертификат:
{cert[:400]}...
"""
        
        keyboard = [
            [InlineKeyboardButton("🔙 Назад к результатам", callback_data="back_to_results")],
            [InlineKeyboardButton("🔄 Найти аналоги", callback_data=f"analogs_{artikul}")]
        ]
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        print(f"❌ Ошибка в show_product_info: {str(e)}")
        await update.callback_query.answer(f"Ошибка: {str(e)}")

async def show_all_products(update, context, results):
    try:
        products = results.get('товары', [])
        if not products:
            await update.callback_query.answer("Нет товаров для отображения")
            return
        
        message = f"📦 Все товары ({len(products)}):\n\n"
        
        for i, product in enumerate(products[:20], 1):  # Показываем первые 20
            name = product.get('наименование', 'Н/Д')[:60]
            artikul = product.get('артикул', 'Н/Д')
            message += f"{i}. {name} ({artikul})\n"
        
        if len(products) > 20:
            message += f"\n... и еще {len(products) - 20} товаров"
        
        keyboard = [[InlineKeyboardButton("🔙 Назад к фильтрам", callback_data="back_to_search")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка: {str(e)}")

# ✅ ЗАПУСК БОТА
if __name__ == "__main__":
    print("🚀 Запускаем улучшенный Telegram бота с фильтрацией по характеристикам...")
    
    try:
        # Загружаем файлы при старте
        print("📁 Загружаем файлы данных...")
        load_files()
        print("✅ Файлы загружены")
        
        # Проверяем систему поиска
        if product_search_system is None:
            print("❌ КРИТИЧЕСКАЯ ОШИБКА: Система поиска DANYE не инициализирована!")
        else:
            print("✅ Система поиска DANYE готова")
        
        # Создаем приложение
        print("🔧 Создаем Telegram приложение...")
        app = ApplicationBuilder().token(TELEGRAM_BOT_TOKEN).build()
        print("✅ Telegram приложение создано")
        
        # Добавляем обработчики
        print("🔧 Добавляем обработчики...")
        app.add_handler(CommandHandler("start", start))
        app.add_handler(CommandHandler("reload", reload_command))
        app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))
        app.add_handler(CallbackQueryHandler(button_handler))
        print("✅ Обработчики добавлены")
        
        print("🚀 Запускаем polling...")
        print("✅ Улучшенный бот с фильтрацией по характеристикам запущен и готов к работе!")
        app.run_polling()
        
    except Exception as e:
        print(f"❌ КРИТИЧЕСКАЯ ОШИБКА при запуске бота: {str(e)}")
        import traceback
        traceback.print_exc()