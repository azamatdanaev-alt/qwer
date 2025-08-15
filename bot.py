import os
import glob
import pandas as pd
import sys
from telegram import Update, ReplyKeyboardMarkup, InlineKeyboardMarkup, InlineKeyboardButton
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, CallbackQueryHandler, ContextTypes, filters
import re

if sys.platform == "win32":
    import codecs
    sys.stdout = codecs.getwriter("utf-8")(sys.stdout.detach())
    sys.stderr = codecs.getwriter("utf-8")(sys.stderr.detach())

TELEGRAM_BOT_TOKEN = "7872730835:AAHZl3atNMfWh-BQMk3RsAvgFLuj5iJ-rX4"

FOLDER_PATH = r"Z:\Marketing\Талгатов Азамат\Данные\Остатки"
CLASSIFIER_PATH = r"Z:\Marketing\Талгатов Азамат\4bot\naimgroup.xlsx"
CLASSIFIER_SHEET = "Классификатор"
PRICE_FOLDER = r"C:\Users\talgatovat\Dropbox\ФОРМЫ"
SRTF_PATH = r"Z:\Marketing\Талгатов Азамат\4bot\srtf.xlsx"
SRTF_SHEET = "Номенклатура"
DANYE_PATH = r"Z:\Marketing\Талгатов Азамат\4bot\DANYE.xlsx"

classifier_df = None
price_df = None
srtf_df = None
product_search_system = None

main_menu = ReplyKeyboardMarkup(
    [["📦 Найти артикул", "🔍 Поиск по названию"], ["🔄 Подобрать аналоги", "ℹ️ Помощь"]],
    resize_keyboard=True
)

def parse_product_characteristics(name: str) -> dict:
    characteristics = {
        'amperage': [],
        'voltage': [],
        'color': [],
        'keys': [],
        'places': [],
        'protection': [],
        'power': [],
        'poles': [],
        'dimensions': []
    }
    
    name_upper = name.upper()
    
    # Улучшенные паттерны для ампеража
    amperage_patterns = [
        r'(\d+[,.]?\d*)\s*[АA](?![А-Я\w])',  # A3,1 или A16 или А25
        r'(\d+[,.]?\d*)\s*АМП',               # 16АМП
        r'(\d+[,.]?\d*)\s*АМПЕР',             # 10АМПЕР
        r'(\d+[,.]?\d*)\s*А(?=\s|$)',         # 25А в конце или перед пробелом
        r'A(\d+[,.]?\d*)',                    # A16, A3,1
        r'А(\d+[,.]?\d*)',                    # А16, А3,1
    ]
    for pattern in amperage_patterns:
        matches = re.findall(pattern, name_upper)
        for match in matches:
            amp_value = match.replace(',', '.')
            try:
                float_val = float(amp_value)
                if float_val == int(float_val):
                    characteristics['amperage'].append(f"{int(float_val)}A")
                else:
                    characteristics['amperage'].append(f"{float_val}A")
            except:
                characteristics['amperage'].append(f"{amp_value}A")
    
    # Улучшенные паттерны для напряжения
    voltage_patterns = [
        r'(\d+)\s*[ВV](?![А-Я\w])',
        r'(\d+)\s*ВОЛЬТ',
        r'(\d+)\s*В(?=\s|$)',
        r'V(\d+)',
        r'В(\d+)',
    ]
    for pattern in voltage_patterns:
        matches = re.findall(pattern, name_upper)
        characteristics['voltage'].extend([f"{v}В" for v in matches])
    
    # Расширенные паттерны для цветов
    color_patterns = [
        r'K\d{2}', r'KNN', r'БЕЛЫЙ', r'ЧЕРНЫЙ', r'СЕРЫЙ', r'КОРИЧНЕВЫЙ',
        r'СЛОНОВАЯ\s*КОСТЬ', r'АНТРАЦИТ', r'БЕЖЕВЫЙ', r'ЖЕМЧУГ',
        r'АЛЮМИНИЙ', r'ТИТАН', r'НИКЕЛЬ', r'ГРАФИТ', r'СИНИЙ', r'КРАСНЫЙ',
        r'ЗЕЛЕНЫЙ', r'ЖЕЛТЫЙ', r'ОРАНЖЕВЫЙ', r'ФИОЛЕТОВЫЙ', r'РОЗОВЫЙ',
        r'ЗОЛОТ\w*', r'СЕРЕБР\w*', r'МЕДН\w*', r'ХРОМ\w*'
    ]
    for pattern in color_patterns:
        matches = re.findall(pattern, name_upper)
        characteristics['color'].extend(matches)
    
    # Значительно улучшенные паттерны для клавиш
    keys_patterns = [
        r'(\d+)-КЛ',                          # 1-КЛ, 2-КЛ
        r'(\d+)\s*КЛ[А-Я]*',                  # 1КЛ, 2КЛАВИШ
        r'(\d+)\s*КЛАВИШ\w*',                 # 1КЛАВИШНЫЙ, 2КЛАВИШНЫЙ
        r'(\d+)\s*-\s*КЛАВИШ\w*',             # 1-КЛАВИШНЫЙ
        r'(\d+)\s*КЛ\.',                      # 1КЛ., 2КЛ.
        r'(\d+)\s*-\s*КЛ\.',                  # 1-КЛ., 2-КЛ.
        r'(\d+)\s*К[ЛL]',                     # 1КЛ, 2КЛ
        r'(\d+)\s*-\s*К[ЛL]',                 # 1-КЛ, 2-КЛ (учитывая возможную замену Л на L)
    ]
    
    # Специальные паттерны для текстового описания клавиш
    special_keys = {
        'ОДНОКЛАВИШН': '1-кл.',
        'ДВУХКЛАВИШН': '2-кл.',
        'ДВУКЛАВИШН': '2-кл.',
        'ТРЕХКЛАВИШН': '3-кл.',
        'ЧЕТЫРЕХКЛАВИШН': '4-кл.',
        'ОДИНАРН': '1-кл.',
        'ДВОЙН': '2-кл.',
        'ТРОЙН': '3-кл.',
        '1-КЛАВИШ': '1-кл.',
        '2-КЛАВИШ': '2-кл.',
        '3-КЛАВИШ': '3-кл.',
        '4-КЛАВИШ': '4-кл.',
    }
    
    for pattern in keys_patterns:
        matches = re.findall(pattern, name_upper)
        characteristics['keys'].extend([f"{k}-кл." for k in matches])
    
    for word, replacement in special_keys.items():
        if word in name_upper:
            characteristics['keys'].append(replacement)
    
    # Улучшенные паттерны для мест
    places_patterns = [
        r'(\d+)-МЕСТ',                        # 1-МЕСТ, 2-МЕСТ
        r'(\d+)\s*МЕСТ\w*',                   # 1МЕСТНЫЙ, 2МЕСТНЫЙ
        r'(\d+)\s*-\s*МЕСТ\w*',               # 1-МЕСТНЫЙ
        r'(\d+)\s*МЕСТ\.',                    # 1МЕСТ., 2МЕСТ.
        r'(\d+)\s*-\s*МЕСТ\.',                # 1-МЕСТ., 2-МЕСТ.
    ]
    
    special_places = {
        'ОДНОМЕСТН': '1-мест.',
        'ДВУХМЕСТН': '2-мест.',
        'ТРЕХМЕСТН': '3-мест.',
        'ЧЕТЫРЕХМЕСТН': '4-мест.',
    }
    
    for pattern in places_patterns:
        matches = re.findall(pattern, name_upper)
        characteristics['places'].extend([f"{p}-мест." for p in matches])
    
    for word, replacement in special_places.items():
        if word in name_upper:
            characteristics['places'].append(replacement)
    
    # Защита IP
    protection_matches = re.findall(r'IP\d{2}', name_upper)
    characteristics['protection'].extend(protection_matches)
    
    # Улучшенные паттерны для мощности
    power_patterns = [
        r'(\d+[,.]?\d*)\s*[ВW][ТT]?(?![А-Я\w])',  # 60ВТ, 100W
        r'(\d+[,.]?\d*)\s*ВАТТ',                   # 60ВАТТ
        r'(\d+[,.]?\d*)\s*Вт(?=\s|$)',             # 60Вт
        r'W(\d+[,.]?\d*)',                         # W60
        r'ВТ(\d+[,.]?\d*)',                        # ВТ60
    ]
    for pattern in power_patterns:
        matches = re.findall(pattern, name_upper)
        for match in matches:
            power_value = match.replace(',', '.')
            try:
                float_val = float(power_value)
                if float_val == int(float_val):
                    characteristics['power'].append(f"{int(float_val)}Вт")
                else:
                    characteristics['power'].append(f"{float_val}Вт")
            except:
                characteristics['power'].append(f"{power_value}Вт")
    
    # Улучшенные паттерны для полюсов
    poles_patterns = [
        r'(\d+)[PП](?![А-Я\w])',              # 1P, 2П
        r'(\d+)\s*ПОЛ\w*',                    # 1ПОЛЮСНЫЙ, 2ПОЛЮСНЫЙ
        r'(\d+)\s*-\s*ПОЛ\w*',                # 1-ПОЛЮСНЫЙ
        r'P(\d+)',                            # P1, P2
        r'П(\d+)',                            # П1, П2
    ]
    
    special_poles = {
        'ОДНОПОЛЮСН': '1P',
        'ДВУХПОЛЮСН': '2P',
        'ДВУПОЛЮСН': '2P',
        'ТРЕХПОЛЮСН': '3P',
        'ЧЕТЫРЕХПОЛЮСН': '4P',
    }
    
    for pattern in poles_patterns:
        matches = re.findall(pattern, name_upper)
        characteristics['poles'].extend([f"{p}P" for p in matches])
    
    for word, replacement in special_poles.items():
        if word in name_upper:
            characteristics['poles'].append(replacement)
    
    # Новый блок: размеры в формате nxn
    dimension_patterns = [
        r'(\d+)\s*[XХx]\s*(\d+)',             # 60x60, 100X100, 50х50
        r'(\d+)\s*НА\s*(\d+)',                # 60НА60, 100НА100
        r'(\d+)[/\\](\d+)',                   # 60/60, 100\100
    ]
    
    for pattern in dimension_patterns:
        matches = re.findall(pattern, name_upper)
        for match in matches:
            dim1, dim2 = match
            characteristics['dimensions'].append(f"{dim1}x{dim2}")
    
    # Убираем дубликаты и сортируем
    for key in characteristics:
        characteristics[key] = sorted(list(set(characteristics[key])))
    
    return characteristics

def extract_characteristics_from_products(products: list) -> dict:
    all_characteristics = {
        'amperage': set(),
        'voltage': set(), 
        'color': set(),
        'keys': set(),
        'places': set(),
        'protection': set(),
        'power': set(),
        'poles': set(),
        'dimensions': set()
    }
    
    for product in products:
        name = product.get('наименование', '')
        chars = parse_product_characteristics(name)
        
        for key, values in chars.items():
            all_characteristics[key].update(values)
    
    result = {}
    for key, values in all_characteristics.items():
        if values and len(values) <= 15:
            sorted_values = sorted(list(values))
            if len(sorted_values) >= 2:
                result[key] = sorted_values
    
    return result

def get_most_important_characteristic(characteristics: dict) -> str:
    """Возвращает наиболее важную характеристику для показа первой"""
    priority = ['amperage', 'voltage', 'protection', 'power', 'color', 'keys', 'places', 'poles', 'dimensions']
    
    for char_type in priority:
        if char_type in characteristics and len(characteristics[char_type]) >= 2:
            return char_type
    
    return None

def filter_products_by_characteristic(products: list, char_type: str, char_value: str) -> list:
    filtered_products = []
    
    for product in products:
        name = product.get('наименование', '')
        chars = parse_product_characteristics(name)
        
        if char_value in chars.get(char_type, []):
            filtered_products.append(product)
    
    return filtered_products

class ProductSearchSystem:
    def __init__(self, file_path: str):
        self.file_path = file_path
        self.df = None
        self.load_data()
    
    def load_data(self):
        try:
            self.df = pd.read_excel(self.file_path, sheet_name=0)
            print(f"DANYE.xlsx загружен: {len(self.df)} строк")
        except Exception as e:
            print(f"Ошибка загрузки DANYE.xlsx: {e}")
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
            
            for _, row in results_df.head(100).iterrows():
                product = {
                    "артикул": row.get('Артикул', ''),
                    "наименование": row.get('Номенклатура', ''),
                    "категория_товара": row.get('Категория товара', ''),
                    "подподгруппа": row.get('Подподгруппа', ''),
                    "подгруппа": row.get('Подгруппа', '')
                }
                results["товары"].append(product)
            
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
        if self.df is None:
            return {"message": "Данные не загружены", "total_found": 0}
        
        try:
            print(f"Накопительная фильтрация: запрос='{original_query}', тип='{filter_type}', значение='{filter_value}'")
            print(f"Предыдущие фильтры: {previous_filters}")
            
            query_lower = original_query.lower().strip()
            search_columns = ['Номенклатура', 'Артикул', 'Категория товара', 'Категория', 'Группа', 'Подгруппа', 'Подподгруппа']
            
            mask = pd.Series([False] * len(self.df))
            for col in search_columns:
                if col in self.df.columns:
                    mask |= self.df[col].astype(str).str.lower().str.contains(query_lower, na=False, regex=False)
            
            filtered_df = self.df[mask]
            
            if previous_filters:
                filter_mapping = {
                    "категория_товара": "Категория товара",
                    "подподгруппа": "Подподгруппа", 
                    "подгруппа": "Подгруппа"
                }
                
                for prev_filter_type, prev_filter_value in previous_filters.items():
                    column = filter_mapping.get(prev_filter_type)
                    if column and column in filtered_df.columns:
                        filtered_df = filtered_df[filtered_df[column].astype(str).str.lower() == prev_filter_value.lower()]
            
            filter_mapping = {
                "категория_товара": "Категория товара",
                "подподгруппа": "Подподгруппа",
                "подгруппа": "Подгруппа"
            }
            
            column = filter_mapping.get(filter_type)
            if column and column in filtered_df.columns:
                filtered_df = filtered_df[filtered_df[column].astype(str).str.lower() == filter_value.lower()]
            
            if filtered_df.empty:
                return {
                    "message": f"Товары не найдены для фильтра '{filter_value}'\n\nПопробуйте выбрать другой фильтр или вернуться к поиску.", 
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
            
            return results
        except Exception as e:
            print(f"Ошибка накопительной фильтрации: {e}")
            return {"message": f"Ошибка накопительной фильтрации: {e}", "total_found": 0}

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
        
        print("Инициализируем систему поиска DANYE...")
        product_search_system = ProductSearchSystem(DANYE_PATH)
        
    except Exception as e:
        print(f"Общая ошибка при загрузке файлов: {str(e)}")

def find_latest_price():
    files = glob.glob(os.path.join(PRICE_FOLDER, "Базовый прайс-лист IEK GROUP от *.xlsm"))
    files = [f for f in files if not os.path.basename(f).startswith("~$")]
    return max(files, key=os.path.getctime) if files else None

def search_products_danye(query, filter_type=None, filter_value=None, previous_filters=None):
    if product_search_system is None:
        return {"message": "Система поиска не инициализирована", "total_found": 0}
    
    try:
        if filter_type and filter_value:
            return product_search_system.filter_products_cumulative(query, filter_type, filter_value, previous_filters)
        else:
            return product_search_system.search_products(query)
    except Exception as e:
        return {"message": f"Ошибка поиска: {str(e)}", "total_found": 0}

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
    if price_df is None:
        return []
    
    try:
        row = price_df[price_df["Артикул"].astype(str).str.strip().str.upper() == artikul.upper()]
        if row.empty:
            return []
        
        analog_columns = []
        
        if len(price_df.columns) > 19:
            analog_columns.append(19)
        
        for col_name in ['Аналоги', 'Analogs', 'Замена', 'Заменители']:
            if col_name in price_df.columns:
                analog_columns.append(col_name)
        
        for col in analog_columns:
            try:
                analogs_str = row.iloc[0, col] if isinstance(col, int) else row.iloc[0][col]
                if pd.notna(analogs_str) and str(analogs_str).strip():
                    separators = [';', ',', '|', '\n']
                    analogs = [str(analogs_str)]
                    
                    for sep in separators:
                        new_analogs = []
                        for analog in analogs:
                            new_analogs.extend([a.strip() for a in analog.split(sep)])
                        analogs = new_analogs
                    
                    analogs = [a for a in analogs if a and a.upper() != artikul.upper()]
                    if analogs:
                        return analogs[:10]
            except:
                continue
        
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

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    welcome_text = """
Добро пожаловать в систему поиска товаров!

Доступные функции:
• Поиск товаров по названию или артикулу
• Фильтрация по категориям и характеристикам
• Получение информации о ценах и остатках
• Поиск аналогов товаров

Как использовать:
Отправьте название товара, я найду результаты и предложу фильтры: сначала по категориям, затем по характеристикам (ампераж, цвет, напряжение и т.д.)!

Примеры запросов:
• выключатель
• розетка с заземлением
• автоматический выключатель
• светильник
"""
    await update.message.reply_text(welcome_text, reply_markup=main_menu)

async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    print(f"Получено сообщение: '{text}' от пользователя {update.effective_user.id}")
    
    if text == "📦 Найти артикул":
        await update.message.reply_text("Введите артикул для поиска:")
        context.user_data['waiting_for'] = 'article'
        return
    elif text == "🔍 Поиск по названию":
        await update.message.reply_text("Введите название товара для поиска:")
        context.user_data['waiting_for'] = 'name'
        return
    elif text == "🔄 Подобрать аналоги":
        await update.message.reply_text("Введите артикул для поиска аналогов:")
        context.user_data['waiting_for'] = 'analogs'
        return
    elif text == "ℹ️ Помощь":
        help_text = """
Помощь по использованию бота:

📦 Найти артикул - поиск информации по конкретному артикулу
🔍 Поиск по названию - поиск товаров с пошаговой фильтрацией
🔄 Подобрать аналоги - поиск аналогов для артикула

Этапы фильтрации:
1. Категории товаров
2. Подподгруппы
3. Подгруппы
4. Характеристики (ампераж, напряжение, цвет и т.д.)

На каждом этапе доступны кнопки "Назад" для возврата к предыдущему уровню.
"""
        await update.message.reply_text(help_text)
        return
    
    waiting_for = context.user_data.get('waiting_for')
    
    if waiting_for == 'article':
        await handle_article_search(update, context, text)
    elif waiting_for == 'analogs':
        await handle_analogs_search(update, context, text)
    else:
        await handle_name_search(update, context, text)
    
    context.user_data.pop('waiting_for', None)

async def handle_article_search(update, context, artikul):
    try:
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
        
        keyboard = [
            [InlineKeyboardButton("🔄 Найти аналоги", callback_data=f"analogs_{artikul}")],
            [InlineKeyboardButton("🔍 Поиск по названию", callback_data="new_search")]
        ]
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text(result, reply_markup=reply_markup)
        
    except Exception as e:
        print(f"Ошибка в handle_article_search: {str(e)}")
        await update.message.reply_text(f"Ошибка при поиске артикула: {str(e)}")

async def handle_analogs_search(update, context, artikul):
    try:
        print(f"Поиск аналогов для артикула: {artikul}")
        analogs = get_analogs(artikul)
        
        if analogs:
            message = f"🔄 Аналоги для {artikul}:\n\n"
            keyboard = []
            
            for analog in analogs[:10]:
                keyboard.append([InlineKeyboardButton(
                    f"📦 {analog}", 
                    callback_data=f"product_{analog}"
                )])
            
            keyboard.append([InlineKeyboardButton(
                "🔙 Назад", 
                callback_data="new_search"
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
                callback_data="new_search"
            )]]
            
            reply_markup = InlineKeyboardMarkup(keyboard)
            await update.message.reply_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        print(f"Ошибка в handle_analogs_search: {str(e)}")
        await update.message.reply_text(f"Ошибка при поиске аналогов: {str(e)}")

async def handle_name_search(update, context, query):
    try:
        print(f"Начинаем поиск по названию: '{query}'")
        context.user_data.clear()
        
        results = search_products_danye(query)
        print(f"Получены результаты: {results.get('total_found', 0)} товаров")
        
        if results.get('total_found', 0) == 0:
            await update.message.reply_text(results.get('message', 'Товары не найдены'))
            return
        
        context.user_data['search_results'] = results
        context.user_data['original_query'] = query
        
        await show_search_results(update, context, results)
        
    except Exception as e:
        print(f"Ошибка в handle_name_search: {str(e)}")
        await update.message.reply_text(f"Ошибка при поиске: {str(e)}")

async def show_search_results(update, context, results):
    try:
        total = results.get('total_found', 0)
        message = f"🔍 Найдено товаров: {total}\n\n"
        
        keyboard = []
        
        context.user_data.pop('category_mapping', None)
        context.user_data.pop('subgroup_mapping', None)
        context.user_data.pop('group_mapping', None)
        context.user_data.pop('char_mapping', None)
        
        if 'категории_товаров' in results and results['категории_товаров']:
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
        
        elif 'товары' in results and results['товары']:
            message += "📦 Найденные товары:\n\n"
            for product in results.get('товары', [])[:10]:
                name = product.get('наименование', 'Н/Д')[:50]
                keyboard.append([InlineKeyboardButton(
                    name, 
                    callback_data=f"product_{product.get('артикул', '')}"
                )])
        
        if not keyboard:
            message += "❌ Товары не найдены"
            keyboard.append([InlineKeyboardButton("🔄 Новый поиск", callback_data="new_search")])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.message.reply_text(f"Ошибка при показе результатов: {str(e)}")

async def show_search_results_edit(update, context, results):
    try:
        total = results.get('total_found', 0)
        message = f"🔍 Найдено товаров: {total}\n\n"
        
        keyboard = []
        
        context.user_data.pop('category_mapping', None)
        context.user_data.pop('subgroup_mapping', None)
        context.user_data.pop('group_mapping', None)
        context.user_data.pop('char_mapping', None)
        
        if 'категории_товаров' in results and results['категории_товаров']:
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
        
        if not keyboard:
            message += "❌ Товары не найдены"
            keyboard.append([InlineKeyboardButton("🔄 Новый поиск", callback_data="new_search")])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка при показе результатов: {str(e)}")

async def button_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    
    try:
        data = query.data
        
        if data.startswith("char_"):
            char_index = data.replace("char_", "")
            char_mapping = context.user_data.get('char_mapping', {})
            
            if char_index in char_mapping:
                char_info = char_mapping[char_index]
                char_type = char_info['type']
                char_value = char_info['value']
                
                current_results = context.user_data.get('search_results', {})
                products = current_results.get('товары', [])
                
                filtered_products = filter_products_by_characteristic(products, char_type, char_value)
                
                if filtered_products:
                    if 'characteristics_filters' not in context.user_data:
                        context.user_data['characteristics_filters'] = {}
                    context.user_data['characteristics_filters'][char_type] = char_value
                    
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
            category_index = data.replace("cat_", "")
            category_mapping = context.user_data.get('category_mapping', {})
            
            if category_index in category_mapping:
                filter_value = category_mapping[category_index]
                filter_type = "категория_товара"
                
                original_query = context.user_data.get('original_query', '')
                
                context.user_data['applied_filters'] = {}
                context.user_data.pop('characteristics_filters', None)
                
                context.user_data['applied_filters'][filter_type] = filter_value
                
                results = search_products_danye(original_query, filter_type, filter_value, None)
                context.user_data['search_results'] = results
                context.user_data['current_filter'] = {'type': filter_type, 'value': filter_value}
                
                await show_filtered_results(update, context, results, filter_type, filter_value)
            else:
                await query.answer("Ошибка: категория не найдена")
        
        elif data.startswith("sub_"):
            subgroup_index = data.replace("sub_", "")
            subgroup_mapping = context.user_data.get('subgroup_mapping', {})
            
            if subgroup_index in subgroup_mapping:
                filter_value = subgroup_mapping[subgroup_index]
                filter_type = "подподгруппа"
                
                original_query = context.user_data.get('original_query', '')
                
                applied_filters = context.user_data.get('applied_filters', {})
                previous_filters = {}
                if 'категория_товара' in applied_filters:
                    previous_filters['категория_товара'] = applied_filters['категория_товара']
                
                context.user_data['applied_filters'][filter_type] = filter_value
                
                results = search_products_danye(original_query, filter_type, filter_value, previous_filters)
                context.user_data['search_results'] = results
                context.user_data['current_filter'] = {'type': filter_type, 'value': filter_value}
                
                await show_filtered_results(update, context, results, filter_type, filter_value)
            else:
                await query.answer("Ошибка: подподгруппа не найдена")
        
        elif data.startswith("grp_"):
            group_index = data.replace("grp_", "")
            group_mapping = context.user_data.get('group_mapping', {})
            
            if group_index in group_mapping:
                filter_value = group_mapping[group_index]
                filter_type = "подгруппа"
                
                original_query = context.user_data.get('original_query', '')
                
                applied_filters = context.user_data.get('applied_filters', {})
                previous_filters = {}
                if 'категория_товара' in applied_filters:
                    previous_filters['категория_товара'] = applied_filters['категория_товара']
                if 'подподгруппа' in applied_filters:
                    previous_filters['подподгруппа'] = applied_filters['подподгруппа']
                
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
            original_query = context.user_data.get('original_query', '')
            if original_query:
                context.user_data.pop('current_filter', None)
                context.user_data.pop('applied_filters', None)
                context.user_data.pop('characteristics_filters', None)
                context.user_data.pop('category_mapping', None)
                context.user_data.pop('subgroup_mapping', None)
                context.user_data.pop('group_mapping', None)
                context.user_data.pop('char_mapping', None)
                
                results = search_products_danye(original_query)
                context.user_data['search_results'] = results
                await show_search_results_edit(update, context, results)
            else:
                await query.answer("Начните новый поиск")
        
        elif data == "back_to_category":
            original_query = context.user_data.get('original_query', '')
            if original_query:
                applied_filters = context.user_data.get('applied_filters', {})
                if 'подподгруппа' in applied_filters:
                    del applied_filters['подподгруппа']
                if 'подгруппа' in applied_filters:
                    del applied_filters['подгруппа']
                
                context.user_data.pop('characteristics_filters', None)
                context.user_data.pop('subgroup_mapping', None)
                context.user_data.pop('group_mapping', None)
                context.user_data.pop('char_mapping', None)
                
                results = search_products_danye(original_query)
                context.user_data['search_results'] = results
                await show_search_results_edit(update, context, results)
            else:
                await query.answer("Начните новый поиск")
        
        elif data == "back_to_subgroup":
            original_query = context.user_data.get('original_query', '')
            applied_filters = context.user_data.get('applied_filters', {})
            
            if original_query and 'категория_товара' in applied_filters:
                if 'подгруппа' in applied_filters:
                    del applied_filters['подгруппа']
                
                context.user_data.pop('characteristics_filters', None)
                context.user_data.pop('group_mapping', None)
                context.user_data.pop('char_mapping', None)
                
                category_filter = applied_filters.get('категория_товара')
                results = search_products_danye(original_query, "категория_товара", category_filter, None)
                context.user_data['search_results'] = results
                await show_filtered_results(update, context, results, "категория_товара", category_filter)
            else:
                await query.answer("Ошибка навигации")
        
        elif data == "back_to_filtered_products":
            current_filter = context.user_data.get('current_filter')
            if current_filter:
                filter_type = current_filter['type']
                filter_value = current_filter['value']
                
                original_query = context.user_data.get('original_query', '')
                applied_filters = context.user_data.get('applied_filters', {})
                
                previous_filters = {}
                if filter_type == "подгруппа":
                    if 'категория_товара' in applied_filters:
                        previous_filters['категория_товара'] = applied_filters['категория_товара']
                    if 'подподгруппа' in applied_filters:
                        previous_filters['подподгруппа'] = applied_filters['подподгруппа']
                elif filter_type == "подподгруппа":
                    if 'категория_товара' in applied_filters:
                        previous_filters['категория_товара'] = applied_filters['категория_товара']
                
                results = search_products_danye(original_query, filter_type, filter_value, previous_filters)
                context.user_data['search_results'] = results
                context.user_data.pop('characteristics_filters', None)
                
                await show_filtered_results(update, context, results, filter_type, filter_value)
            else:
                await query.answer("Ошибка: не удается вернуться")
        
        elif data == "new_search":
            context.user_data.clear()
            message = "🔍 Введите новый поисковый запрос:\n\n"
            message += "Примеры:\n"
            message += "• автоматический выключатель\n"
            message += "• розетка с заземлением\n"
            message += "• выключатель света\n"
            message += "• светильник"
            
            await query.edit_message_text(message)
            await query.answer("Введите новый запрос")
        
        elif data.startswith("analogs_"):
            artikul = data.replace("analogs_", "")
            print(f"Поиск аналогов для артикула: {artikul}")
            
            analogs = get_analogs(artikul)
            
            if analogs:
                message = f"🔄 Аналоги для {artikul}:\n\n"
                keyboard = []
                
                for analog in analogs[:10]:
                    keyboard.append([InlineKeyboardButton(
                        f"📦 {analog}", 
                        callback_data=f"product_{analog}"
                    )])
                
                keyboard.append([InlineKeyboardButton(
                    "🔙 Назад", 
                    callback_data="back_to_filtered_products"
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
                    [InlineKeyboardButton("🔙 Назад", callback_data="back_to_filtered_products")],
                    [InlineKeyboardButton("🔍 Поиск по названию", callback_data="new_search")]
                ]
                
                reply_markup = InlineKeyboardMarkup(keyboard)
                await query.edit_message_text(message, reply_markup=reply_markup)
    
    except Exception as e:
        await query.answer(f"Ошибка: {str(e)}")

async def show_filtered_results(update, context, results, filter_type, filter_value):
    try:
        total = results.get('total_found', 0)
        
        if total == 0 or results.get('empty_filter', False):
            message = results.get('message', f"Товары не найдены для фильтра '{filter_value}'")
            
            back_button = "back_to_search"
            if filter_type == "подподгруппа":
                back_button = "back_to_category"
            elif filter_type == "подгруппа":
                back_button = "back_to_subgroup"
            
            keyboard = [
                [InlineKeyboardButton("🔙 Назад", callback_data=back_button)],
                [InlineKeyboardButton("🔄 Новый поиск", callback_data="new_search")]
            ]
            
            reply_markup = InlineKeyboardMarkup(keyboard)
            await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
            return
        
        message = f"🔍 Фильтр: {filter_value}\nНайдено: {total} товаров\n\n"
        
        keyboard = []
        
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
                if 'subgroup_mapping' not in context.user_data:
                    context.user_data['subgroup_mapping'] = {}
                context.user_data['subgroup_mapping'][str(i)] = sub_name
            
            keyboard.append([InlineKeyboardButton("🔙 К категориям", callback_data="back_to_search")])
        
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
                if 'group_mapping' not in context.user_data:
                    context.user_data['group_mapping'] = {}
                context.user_data['group_mapping'][str(i)] = sub_name
            
            keyboard.append([InlineKeyboardButton("🔙 К категориям", callback_data="back_to_category")])
        
        else:
            products = results.get('товары', [])
            
            characteristics = extract_characteristics_from_products(products)
            
            if characteristics and filter_type == "подгруппа":
                most_important = get_most_important_characteristic(characteristics)
                
                if most_important:
                    char_name_map = {
                        'amperage': 'Ампераж',
                        'voltage': 'Напряжение',
                        'color': 'Цвет',
                        'keys': 'Клавиши',
                        'places': 'Места',
                        'protection': 'Защита',
                        'power': 'Мощность',
                        'poles': 'Полюса',
                        'dimensions': 'Размеры'
                    }
                    
                    char_display_name = char_name_map.get(most_important, most_important)
                    message += f"🎯 Фильтр по {char_display_name}:\n\n"
                    
                    context.user_data['char_mapping'] = {}
                    char_index = 0
                    
                    values = characteristics[most_important][:4]
                    
                    for i in range(0, len(values), 2):
                        row = []
                        for value in values[i:i+2]:
                            button_text = f"{char_display_name}: {value}"
                            callback_data = f"char_{char_index}"
                            row.append(InlineKeyboardButton(button_text, callback_data=callback_data))
                            
                            context.user_data['char_mapping'][str(char_index)] = {
                                'type': most_important,
                                'value': value
                            }
                            char_index += 1
                        
                        keyboard.append(row)
            
            message += f"📦 Товары ({len(products)}):\n\n"
            
            for i, product in enumerate(products[:5]):
                name = product.get('наименование', 'Н/Д')
                artikul = product.get('артикул', 'Н/Д')
                
                short_name = name[:30] + "..." if len(name) > 30 else name
                
                keyboard.append([InlineKeyboardButton(
                    short_name,
                    callback_data=f"product_{artikul}"
                )])
            
            if len(products) > 5:
                keyboard.append([InlineKeyboardButton(
                    f"📋 Показать все товары ({len(products)})", 
                    callback_data="show_products_page_0"
                )])
            
            if filter_type == "подгруппа":
                keyboard.append([InlineKeyboardButton("🔙 К подподгруппам", callback_data="back_to_subgroup")])
            else:
                keyboard.append([InlineKeyboardButton("🔙 Назад", callback_data="back_to_search")])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка при фильтрации: {str(e)}")

async def show_filtered_products_by_characteristic(update, context, results, char_type, char_value):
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
            'poles': 'Полюса',
            'dimensions': 'Размеры'
        }
        
        char_display_name = char_name_map.get(char_type, char_type)
        
        message = f"🎯 Фильтр: {char_display_name} = {char_value}\n"
        message += f"Найдено: {total} товаров\n\n"
        
        keyboard = []
        
        characteristics = extract_characteristics_from_products(products)
        
        if char_type in characteristics:
            del characteristics[char_type]
        
        if characteristics:
            next_important = get_most_important_characteristic(characteristics)
            
            if next_important:
                next_char_name = char_name_map.get(next_important, next_important)
                message += f"🔍 Дополнительный фильтр по {next_char_name}:\n\n"
                
                context.user_data['char_mapping'] = {}
                char_index = 0
                
                values = characteristics[next_important][:4]
                
                for i in range(0, len(values), 2):
                    row = []
                    for value in values[i:i+2]:
                        button_text = f"{next_char_name}: {value}"
                        callback_data = f"char_{char_index}"
                        row.append(InlineKeyboardButton(button_text, callback_data=callback_data))
                        
                        context.user_data['char_mapping'][str(char_index)] = {
                            'type': next_important,
                            'value': value
                        }
                        char_index += 1
                    
                    keyboard.append(row)
        
        if total <= 8:
            message += f"📦 Найденные товары:\n\n"
            for i, product in enumerate(products[:8], 1):
                name = product.get('наименование', 'Н/Д')[:60]
                artikul = product.get('артикул', 'Н/Д')
                short_name = name[:30] + "..." if len(name) > 30 else name
                keyboard.append([InlineKeyboardButton(
                    f"{i}. {short_name}", 
                    callback_data=f"product_{artikul}"
                )])
        else:
            keyboard.append([InlineKeyboardButton(
                f"📋 Показать товары ({total})", 
                callback_data="show_products_page_0"
            )])
        
        keyboard.append([InlineKeyboardButton(
            "🗑️ Убрать фильтр по характеристикам", 
            callback_data="back_to_filtered_products"
        )])
        
        keyboard.append([InlineKeyboardButton(
            "🏠 К результатам поиска", 
            callback_data="back_to_search"
        )])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка при фильтрации: {str(e)}")

async def show_products_page(update, context, results, page=0):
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
        
        for product in page_products:
            name = product.get('наименование', 'Н/Д')
            artikul = product.get('артикул', 'Н/Д')
            
            button_name = name[:45] + "..." if len(name) > 45 else name
            keyboard.append([InlineKeyboardButton(
                button_name, 
                callback_data=f"product_{artikul}"
            )])
        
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
        
        keyboard.append([InlineKeyboardButton("🔙 К фильтрам", callback_data="back_to_filtered_products")])
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка пагинации: {str(e)}")

async def show_product_info(update, context, artikul):
    try:
        name = "Не найдено"
        subgroup = "Не найдена"
        category = "Не найдена"
        
        if product_search_system and product_search_system.df is not None:
            danye_row = product_search_system.df[
                product_search_system.df['Артикул'].astype(str).str.strip().str.upper() == artikul.upper()
            ]
            
            if not danye_row.empty:
                name = danye_row.iloc[0].get('Номенклатура', 'Не найдено')
                subgroup = danye_row.iloc[0].get('Подгруппа', 'Не найдена')
                category = danye_row.iloc[0].get('Категория товара', 'Не найдена')
        
        price = get_price_from_latest_price(artikul)
        stock = get_stock(artikul)
        brand, cert = get_brand_and_cert(artikul)
        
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
                'poles': '🔌 Полюса',
                'dimensions': '📏 Размеры'
            }
            
            for char_type, values in characteristics.items():
                if values and char_type in char_names:
                    message += f"{char_names[char_type]}: {', '.join(values)}\n"
        
        message += f"""
📜 Сертификат:
{cert[:400]}...
"""
        
        keyboard = [
            [InlineKeyboardButton("🔙 Назад к товарам", callback_data="back_to_filtered_products")],
            [InlineKeyboardButton("🔄 Найти аналоги", callback_data=f"analogs_{artikul}")]
        ]
        
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        print(f"Ошибка в show_product_info: {str(e)}")
        await update.callback_query.answer(f"Ошибка: {str(e)}")

async def show_all_products(update, context, results):
    try:
        products = results.get('товары', [])
        if not products:
            await update.callback_query.answer("Нет товаров для отображения")
            return
        
        message = f"📦 Все товары ({len(products)}):\n\n"
        
        for i, product in enumerate(products[:20], 1):
            name = product.get('наименование', 'Н/Д')[:60]
            artikul = product.get('артикул', 'Н/Д')
            message += f"{i}. {name} ({artikul})\n"
        
        if len(products) > 20:
            message += f"\n... и еще {len(products) - 20} товаров"
        
        keyboard = [[InlineKeyboardButton("🔙 Назад к фильтрам", callback_data="back_to_filtered_products")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await update.callback_query.edit_message_text(message, reply_markup=reply_markup)
        
    except Exception as e:
        await update.callback_query.answer(f"Ошибка: {str(e)}")

if __name__ == "__main__":
    print("Запускаем улучшенный Telegram бота...")
    
    try:
        print("Загружаем файлы данных...")
        load_files()
        print("Файлы загружены")
        
        if product_search_system is None:
            print("КРИТИЧЕСКАЯ ОШИБКА: Система поиска DANYE не инициализирована!")
        else:
            print("Система поиска DANYE готова")
        
        print("Создаем Telegram приложение...")
        app = ApplicationBuilder().token(TELEGRAM_BOT_TOKEN).build()
        print("Telegram приложение создано")
        
        print("Добавляем обработчики...")
        app.add_handler(CommandHandler("start", start))
        app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))
        app.add_handler(CallbackQueryHandler(button_handler))
        print("Обработчики добавлены")
        
        print("Запускаем polling...")
        print("Улучшенный бот запущен и готов к работе!")
        app.run_polling()
        
    except Exception as e:
        print(f"КРИТИЧЕСКАЯ ОШИБКА при запуске бота: {str(e)}")
        import traceback
        traceback.print_exc()