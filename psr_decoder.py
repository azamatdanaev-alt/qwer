#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PSR Product Code Decoder
Декодер кодов продукции PSR согласно таблице структуры кодов
"""

class PSRDecoder:
    def __init__(self):
        # Таблица декодирования согласно предоставленной структуре
        self.series_codes = {
            'MGN': 'MAGNUM NEXT'
        }
        
        self.product_codes = {
            'SR': 'силовые соединители',
            'SN': 'силовые соединители MAGNUM'
        }
        
        self.type_codes = {
            '0': 'вилка силовая переносная',
            '1': 'розетка силовая стационарная', 
            '2': 'розетка силовая переносная',
            '3': 'вилка силовая скрытая',
            '4': 'розетка силовая скрытая',
            '5': 'вилка силовая стационарная',
            '6': 'розетка силовая панельная',
            '7': 'розетка силовая панельная скрытая'
        }
        
        self.voltage_codes = {
            '0': '200-415В (220-250/380-415В)',
            '1': '220В (200-250В)',
            '2': '380В (380-415В)', 
            '3': '110В'
        }
        
        self.modification_codes = {
            '0': 'без модификации',
            '1': 'с защитной крышкой',
            '2': 'с з/к с крышкой',
            '3': 'с з/к с з/ш с крышкой',
            '4': 'с увеличенным фланцем с з/к с крышкой',
            '5': 'с механической блокировкой и выключателем',
            '6': 'с фазоинвертором'
        }
        
        self.operation_conditions = {
            '': 'нормальные условия',
            '1': 'тяжелые условия'
        }

    def decode_psr_code(self, code):
        """
        Декодирует PSR код согласно таблице структуры
        Пример: PSR02-063-5
        """
        try:
            # Убираем префикс PSR если есть
            if code.startswith('PSR'):
                code = code[3:]
            
            # Разбираем код по частям
            parts = code.split('-')
            if len(parts) < 3:
                return {"error": f"Неверный формат кода: {code}"}
            
            main_part = parts[0]  # "02"
            current_part = parts[1]  # "063" 
            last_part = parts[2]  # "5"
            
            result = {
                'original_code': f'PSR{code}',
                'series': 'PSR (силовые разъемы)',
                'decoded_parts': {}
            }
            
            # Позиция 3-4: Тип и напряжение (в main_part)
            if len(main_part) >= 2:
                type_code = main_part[0]  # первая цифра - тип
                voltage_code = main_part[1]  # вторая цифра - напряжение
                
                result['decoded_parts']['type'] = {
                    'code': type_code,
                    'description': self.type_codes.get(type_code, f'Неизвестный тип: {type_code}')
                }
                
                result['decoded_parts']['voltage'] = {
                    'code': voltage_code,
                    'description': self.voltage_codes.get(voltage_code, f'Неизвестное напряжение: {voltage_code}')
                }
            
            # Позиция 6: Номинальный ток (current_part)
            current_value = int(current_part) if current_part.isdigit() else current_part
            result['decoded_parts']['current'] = {
                'code': current_part,
                'value': f'{current_value}А' if isinstance(current_value, int) else current_part
            }
            
            # Позиция 7: Количество полюсов (первая цифра last_part)
            if last_part:
                poles_code = last_part[0]
                result['decoded_parts']['poles'] = {
                    'code': poles_code,
                    'value': f'{poles_code} полюсов'
                }
                
                # Позиция 8: Модификация (остальные цифры last_part)
                if len(last_part) > 1:
                    mod_code = last_part[1]
                    result['decoded_parts']['modification'] = {
                        'code': mod_code,
                        'description': self.modification_codes.get(mod_code, f'Неизвестная модификация: {mod_code}')
                    }
            
            # Формируем полное описание
            type_desc = result['decoded_parts'].get('type', {}).get('description', '')
            voltage_desc = result['decoded_parts'].get('voltage', {}).get('description', '')
            current_desc = result['decoded_parts'].get('current', {}).get('value', '')
            poles_desc = result['decoded_parts'].get('poles', {}).get('value', '')
            mod_desc = result['decoded_parts'].get('modification', {}).get('description', 'без модификации')
            
            result['full_description'] = f"{type_desc}, {voltage_desc}, {current_desc}, {poles_desc}, {mod_desc}"
            
            return result
            
        except Exception as e:
            return {"error": f"Ошибка при декодировании: {str(e)}"}

    def print_decoded(self, code):
        """Выводит декодированную информацию в удобном формате"""
        result = self.decode_psr_code(code)
        
        if 'error' in result:
            print(f"ОШИБКА: {result['error']}")
            return
            
        print(f"\n=== Декодирование PSR кода ===")
        print(f"Исходный код: {result['original_code']}")
        print(f"Серия: {result['series']}")
        print(f"\nДетализация:")
        
        for part_name, part_info in result['decoded_parts'].items():
            if part_name == 'type':
                print(f"  Тип изделия: {part_info['description']} (код: {part_info['code']})")
            elif part_name == 'voltage':
                print(f"  Напряжение: {part_info['description']} (код: {part_info['code']})")
            elif part_name == 'current':
                print(f"  Номинальный ток: {part_info['value']} (код: {part_info['code']})")
            elif part_name == 'poles':
                print(f"  Количество полюсов: {part_info['value']} (код: {part_info['code']})")
            elif part_name == 'modification':
                print(f"  Модификация: {part_info['description']} (код: {part_info['code']})")
        
        print(f"\nПолное описание: {result['full_description']}")


def main():
    decoder = PSRDecoder()
    
    # Тестируем с примером из задачи
    test_code = "PSR02-063-5"
    print(f"Тестирование с кодом: {test_code}")
    decoder.print_decoded(test_code)
    
    # Дополнительные тесты
    test_codes = [
        "PSR00-016-4",  # вилка переносная, 200-415В, 16А, 4 полюса
        "PSR12-032-3",  # розетка стационарная, 380В, 32А, 3 полюса  
        "PSR26-125-5"   # розетка переносная, 380В, 125А, 5 полюсов
    ]
    
    for code in test_codes:
        print(f"\n" + "="*50)
        decoder.print_decoded(code)


if __name__ == "__main__":
    main()