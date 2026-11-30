#!/usr/bin/env python3
# -*- coding: utf-8 -*-

# ============ УСТАНОВКА БИБЛИОТЕК ============
# pip install customtkinter pandas requests openpyxl

import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import requests
import threading
import time
import os
import re
from datetime import datetime

# Настройка темы
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


class SmartAddressParser:
    
    @staticmethod
    def parse_address(text):
        
        if pd.isna(text) or not str(text).strip():
            return None
        
        text = str(text).strip()
        
        # Удаляем почтовый индекс (6 цифр подряд)
        text = re.sub(r'\b\d{6}\b,?\s*', '', text)
        
        # Удаляем страну если есть
        countries = ['россия', 'рф', 'rf', 'russia']
        for country in countries:
            if text.lower().startswith(country + ',') or text.lower().startswith(country + ' '):
                text = text[len(country):].lstrip(', ').strip()
        
        result = {
            'country': 'Россия',  # По умолчанию
            'city': None,
            'street': None,
            'house': None,
            'building': None,
            'corpus': None,
            'apartment': None,
            'original': text
        }
        
        # Ищем город
        city_patterns = [
            r'г\.?\s*([^,]+)',
            r'город\s*([^,]+)',
            r'гор\.?\s*([^,]+)',
            r'^([А-ЯЁ][а-яё]+(?:[- ][А-ЯЁ][а-яё]+)?)'
        ]
        
        for pattern in city_patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                city = match.group(1).strip()
                if len(city) > 2 and not any(x in city.lower() for x in ['улица', 'проспект', 'дом']):
                    result['city'] = city
                    text = text.replace(match.group(0), '').strip(' ,')
                    break
        
        # Ищем дом
        house_patterns = [
            r'д\.?\s*(\d+[а-яА-Я]?(?:/\d+)?)',
            r'дом\s*(\d+[а-яА-Я]?(?:/\d+)?)',
            r',\s*(\d+[а-яА-Я]?(?:/\d+)?)\s*(?:,|$)',
            r'\s(\d+[а-яА-Я]?)\s*$'
        ]
        
        for pattern in house_patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                result['house'] = match.group(1).strip()
                text = text.replace(match.group(0), '').strip(' ,')
                break
        
        # Ищем корпус
        corpus_patterns = [
            r'корп\.?\s*(\d+[а-яА-Я]?)',
            r'корпус\s*(\d+[а-яА-Я]?)',
            r'к\.?\s*(\d+[а-яА-Я]?)'
        ]
        
        for pattern in corpus_patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                result['corpus'] = match.group(1).strip()
                text = text.replace(match.group(0), '').strip(' ,')
                break
        
        # Ищем строение
        building_patterns = [
            r'стр\.?\s*(\d+[а-яА-Я]?)',
            r'строение\s*(\d+[а-яА-Я]?)',
            r'литер\s*([а-яА-Я])'
        ]
        
        for pattern in building_patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                result['building'] = match.group(1).strip()
                text = text.replace(match.group(0), '').strip(' ,')
                break
        
        # То что осталось — вероятно улица
        if text.strip(' ,'):
            result['street'] = text.strip(' ,').strip()
        
        return result


class UniversalGeocoder(ctk.CTk):
    """УНИВЕРСАЛЬНЫЙ геокодер — читает ЛЮБЫЕ Excel файлы"""
    
    def __init__(self):
        super().__init__()
        
        self.title("🌍 УНИВЕРСАЛЬНЫЙ ГЕОКОДЕР")
        self.geometry("1000x800")
        
        # Переменные
        self.api_key = tk.StringVar()
        self.file_path = tk.StringVar()
        self.processing = False
        
        # Настройки парсинга
        self.parse_mode = tk.StringVar(value="auto")
        
        # Создаем прокручиваемый интерфейс
        self.create_scrollable_interface()
    
    def create_scrollable_interface(self):
        """Создание интерфейса с прокруткой"""
        
        # ============ ГЛАВНЫЙ КОНТЕЙНЕР С ПРОКРУТКОЙ ============
        self.main_canvas = tk.Canvas(self, highlightthickness=0, bg='#2b2b2b')
        self.main_canvas.pack(side="left", fill="both", expand=True)
        
        # Добавляем скроллбар
        self.scrollbar = ctk.CTkScrollbar(self, orientation="vertical", command=self.main_canvas.yview)
        self.scrollbar.pack(side="right", fill="y")
        
        self.main_canvas.configure(yscrollcommand=self.scrollbar.set)
        
        # Фрейм для содержимого
        self.scrollable_frame = ctk.CTkFrame(self.main_canvas)
        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: self.main_canvas.configure(scrollregion=self.main_canvas.bbox("all"))
        )
        
        self.canvas_window = self.main_canvas.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        
        # Привязываем прокрутку колесиком
        def _on_mousewheel(event):
            self.main_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")
        
        self.main_canvas.bind("<MouseWheel>", _on_mousewheel)
        self.scrollable_frame.bind("<MouseWheel>", _on_mousewheel)
        
        # ============ ТЕПЕРЬ ВСЕ ВИДЖЕТЫ СОЗДАЕМ В scrollable_frame ============
        self.create_widgets_in_frame()
    
    def create_widgets_in_frame(self):
        
        # Заголовок
        self.title_label = ctk.CTkLabel(
            self.scrollable_frame,
            text="🌍 УНИВЕРСАЛЬНЫЙ ГЕОКОДЕР",
            font=ctk.CTkFont(size=28, weight="bold")
        )
        self.title_label.pack(pady=20)
        
        sub_title = ctk.CTkLabel(
            self.scrollable_frame,
            text="Работает с ЛЮБЫМ форматом адресов",
            font=ctk.CTkFont(size=16),
            text_color="gray"
        )
        sub_title.pack(pady=(0, 20))
        
        # ============ API КЛЮЧ ============
        self.api_frame = ctk.CTkFrame(self.scrollable_frame)
        self.api_frame.pack(fill="x", padx=20, pady=10)
        
        self.api_label = ctk.CTkLabel(
            self.api_frame,
            text="🔑 API ключ Яндекс.Карт:",
            font=ctk.CTkFont(size=16, weight="bold")
        )
        self.api_label.pack(anchor="w", padx=10, pady=5)
        
        self.api_entry = ctk.CTkEntry(
            self.api_frame,
            placeholder_text="Вставьте API ключ (Ctrl+V)",
            width=600,
            height=45,
            show="*"
        )
        self.api_entry.pack(padx=10, pady=5)
        
        self.api_entry.bind("<Control-v>", self.paste_from_clipboard)
        self.api_entry.bind("<Control-V>", self.paste_from_clipboard)
        self.api_entry.bind("<Button-3>", self.paste_from_context)
        
        self.show_button = ctk.CTkButton(
            self.api_frame,
            text="👁️ Показать ключ",
            width=150,
            height=35,
            command=self.toggle_api_visibility
        )
        self.show_button.pack(pady=5)
        
        # ============ ФАЙЛ ============
        self.file_frame = ctk.CTkFrame(self.scrollable_frame)
        self.file_frame.pack(fill="x", padx=20, pady=10)
        
        self.file_label = ctk.CTkLabel(
            self.file_frame,
            text="📁 Файл с адресами:",
            font=ctk.CTkFont(size=16, weight="bold")
        )
        self.file_label.pack(anchor="w", padx=10, pady=5)
        
        file_select_frame = ctk.CTkFrame(self.file_frame)
        file_select_frame.pack(fill="x", padx=10, pady=5)
        
        self.file_entry = ctk.CTkEntry(
            file_select_frame,
            placeholder_text="Выберите Excel или CSV файл",
            width=500,
            height=45
        )
        self.file_entry.pack(side="left", padx=(0, 10))
        
        self.file_button = ctk.CTkButton(
            file_select_frame,
            text="📂 Обзор",
            width=120,
            height=45,
            command=self.select_file
        )
        self.file_button.pack(side="left")
        
        # ============ РЕЖИМ ПАРСИНГА ============
        self.parse_frame = ctk.CTkFrame(self.scrollable_frame)
        self.parse_frame.pack(fill="x", padx=20, pady=10)
        
        self.parse_label = ctk.CTkLabel(
            self.parse_frame,
            text="🔧 РЕЖИМ ЧТЕНИЯ ФАЙЛА:",
            font=ctk.CTkFont(size=16, weight="bold")
        )
        self.parse_label.pack(anchor="w", padx=10, pady=5)
        
        # Радио-кнопки выбора режима
        modes_frame = ctk.CTkFrame(self.parse_frame)
        modes_frame.pack(fill="x", padx=20, pady=5)
        
        self.auto_mode = ctk.CTkRadioButton(
            modes_frame,
            text="🎯 УМНЫЙ РЕЖИМ (определяет автоматически)",
            variable=self.parse_mode,
            value="auto",
            font=ctk.CTkFont(size=14, weight="bold")
        )
        self.auto_mode.pack(anchor="w", pady=5)
        
        auto_hint = ctk.CTkLabel(
            modes_frame,
            text="  • Адреса в одной колонке или в разных\n  • Со страной или без\n  • Любой формат записи",
            font=ctk.CTkFont(size=12),
            text_color="gray",
            justify="left"
        )
        auto_hint.pack(anchor="w", padx=20, pady=(0, 10))
        
        self.column_mode = ctk.CTkRadioButton(
            modes_frame,
            text="📊 РУЧНОЙ РЕЖИМ (выбрать колонки)",
            variable=self.parse_mode,
            value="manual",
            font=ctk.CTkFont(size=14)
        )
        self.column_mode.pack(anchor="w", pady=5)
        
        manual_hint = ctk.CTkLabel(
            modes_frame,
            text="  • Самостоятельно укажете колонки\n  • Для сложных случаев",
            font=ctk.CTkFont(size=12),
            text_color="gray",
            justify="left"
        )
        manual_hint.pack(anchor="w", padx=20, pady=(0, 5))
        
        # ============ КНОПКИ ============
        self.control_frame = ctk.CTkFrame(self.scrollable_frame)
        self.control_frame.pack(fill="x", padx=20, pady=20)
        
        self.start_button = ctk.CTkButton(
            self.control_frame,
            text="🚀 НАЧАТЬ ОБРАБОТКУ",
            font=ctk.CTkFont(size=18, weight="bold"),
            height=60,
            fg_color="green",
            hover_color="darkgreen",
            command=self.start_processing
        )
        self.start_button.pack(side="left", padx=10, expand=True, fill="x")
        
        self.stop_button = ctk.CTkButton(
            self.control_frame,
            text="⏹️ ОСТАНОВИТЬ",
            font=ctk.CTkFont(size=18, weight="bold"),
            height=60,
            fg_color="gray",
            state="disabled",
            command=self.stop_processing
        )
        self.stop_button.pack(side="left", padx=10, expand=True, fill="x")
        
        # ============ ПРОГРЕСС ============
        self.progress_frame = ctk.CTkFrame(self.scrollable_frame)
        self.progress_frame.pack(fill="x", padx=20, pady=10)
        
        self.progress_bar = ctk.CTkProgressBar(self.progress_frame, height=25)
        self.progress_bar.pack(fill="x", padx=10, pady=10)
        self.progress_bar.set(0)
        
        self.progress_label = ctk.CTkLabel(
            self.progress_frame,
            text="Готов к работе",
            font=ctk.CTkFont(size=14)
        )
        self.progress_label.pack(pady=5)
        
        # ============ ЛОГ ============
        self.log_frame = ctk.CTkFrame(self.scrollable_frame)
        self.log_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        self.log_label = ctk.CTkLabel(
            self.log_frame,
            text="📋 Журнал обработки:",
            font=ctk.CTkFont(size=16, weight="bold")
        )
        self.log_label.pack(anchor="w", padx=10, pady=5)
        
        self.log_text = ctk.CTkTextbox(
            self.log_frame,
            font=ctk.CTkFont(family="Consolas", size=12),
            wrap="word",
            height=200
        )
        self.log_text.pack(fill="both", expand=True, padx=10, pady=10)
        
        # Прокрутка лога
        def on_log_mousewheel(event):
            self.log_text.yview_scroll(int(-1 * (event.delta / 120)), "units")
            return "break"
        
        self.log_text.bind("<MouseWheel>", on_log_mousewheel)
        self.log_text.bind("<Enter>", lambda e: self.log_text.focus_set())
        self.log_text.focus_set()
        
        # ============ СТАТУС ============
        self.status_label = ctk.CTkLabel(
            self.scrollable_frame,
            text="✅ Программа готова к работе",
            font=ctk.CTkFont(size=14)
        )
        self.status_label.pack(pady=20)
    
    def paste_from_clipboard(self, event=None):
        try:
            clipboard_text = self.clipboard_get()
            self.api_entry.delete(0, "end")
            self.api_entry.insert(0, clipboard_text)
            self.log("🔑 API ключ вставлен")
        except:
            self.log("⚠️ Ошибка вставки")
        return "break"
    
    def paste_from_context(self, event=None):
        try:
            clipboard_text = self.clipboard_get()
            self.api_entry.delete(0, "end")
            self.api_entry.insert(0, clipboard_text)
        except:
            pass
    
    def toggle_api_visibility(self):
        if self.api_entry.cget("show") == "*":
            self.api_entry.configure(show="")
            self.show_button.configure(text="🔒 Скрыть ключ")
        else:
            self.api_entry.configure(show="*")
            self.show_button.configure(text="👁️ Показать ключ")
    
    def select_file(self):
        filename = filedialog.askopenfilename(
            title="Выберите файл с адресами",
            filetypes=[
                ("Все файлы", "*.xlsx *.xls *.csv"),
                ("Excel", "*.xlsx *.xls"),
                ("CSV", "*.csv")
            ]
        )
        if filename:
            self.file_entry.delete(0, "end")
            self.file_entry.insert(0, filename)
            self.log(f"✅ Выбран файл: {os.path.basename(filename)}")
            
            # Анализируем файл
            self.analyze_file(filename)
    
    def analyze_file(self, filename):
        """Анализирует структуру файла и показывает подсказки"""
        try:
            if filename.endswith('.csv'):
                df = pd.read_csv(filename, nrows=5, encoding='utf-8-sig')
            else:
                df = pd.read_excel(filename, nrows=5, dtype=str)
            
            self.log("\n🔍 АНАЛИЗ ФАЙЛА:")
            self.log(f"   • Колонки: {', '.join(df.columns)}")
            self.log(f"   • Строк: {len(df)}")
            
            # Проверяем, есть ли колонка с адресом
            address_cols = []
            for col in df.columns:
                sample = str(df[col].iloc[0]) if len(df) > 0 else ""
                if any(x in sample for x in ['Москв', 'СПб', 'ул', 'дом', 'г.', 'город']):
                    address_cols.append(col)
            
            if address_cols:
                self.log(f"   ✅ Найдены колонки с адресами: {', '.join(address_cols)}")
                if len(df.columns) == 1:
                    self.log("   ℹ️ Файл в формате 'одна колонка с адресом'")
                else:
                    self.log("   ℹ️ Файл в формате 'несколько колонок'")
            else:
                self.log("   ⚠️ Не удалось определить колонки с адресами")
            
            self.log("")
            
        except Exception as e:
            self.log(f"⚠️ Ошибка анализа: {e}")
    
    def log(self, message):
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert("end", f"[{timestamp}] {message}\n")
        self.log_text.see("end")
        self.update()
    
    def start_processing(self):
        if not self.api_entry.get():
            messagebox.showerror("Ошибка", "Введите API ключ!")
            return
        
        if not self.file_entry.get():
            messagebox.showerror("Ошибка", "Выберите файл!")
            return
        
        self.processing = True
        self.start_button.configure(state="disabled")
        self.stop_button.configure(state="normal", fg_color="red")
        self.status_label.configure(text="⏳ Обработка...")
        
        thread = threading.Thread(target=self.process)
        thread.daemon = True
        thread.start()
    
    def stop_processing(self):
        self.processing = False
        self.log("⏹️ Обработка остановлена")
    
    def parse_addresses(self, df):
        """УМНЫЙ ПАРСИНГ — работает с ЛЮБЫМ форматом"""
        parsed_rows = []
        
        # Случай 1: Одна колонка с полным адресом
        if len(df.columns) == 1:
            addr_col = df.columns[0]
            self.log("   📌 Режим: одна колонка с адресом")
            
            for _, row in df.iterrows():
                addr_text = str(row[addr_col])
                parsed = SmartAddressParser.parse_address(addr_text)
                if parsed:
                    parsed['original'] = addr_text
                    parsed_rows.append(parsed)
        
        # Случай 2: Несколько колонок
        else:
            # Ищем колонки по названиям
            column_map = self.find_address_columns(df)
            
            if column_map['address']:
                # Есть колонка с полным адресом
                self.log("   📌 Режим: колонка с полным адресом")
                addr_col = column_map['address']
                
                for _, row in df.iterrows():
                    addr_text = str(row[addr_col])
                    parsed = SmartAddressParser.parse_address(addr_text)
                    if parsed:
                        # Дополняем из других колонок
                        if column_map['city'] and pd.notna(row[column_map['city']]):
                            parsed['city'] = str(row[column_map['city']]).strip()
                        if column_map['street'] and pd.notna(row[column_map['street']]):
                            parsed['street'] = str(row[column_map['street']]).strip()
                        if column_map['house'] and pd.notna(row[column_map['house']]):
                            parsed['house'] = str(row[column_map['house']]).strip()
                        
                        parsed['original'] = addr_text
                        parsed_rows.append(parsed)
            
            else:
                # Раздельные колонки
                self.log("   📌 Режим: раздельные колонки")
                
                city_col = column_map['city'] or self.guess_column(df, ['город', 'city', 'г.'])
                street_col = column_map['street'] or self.guess_column(df, ['улица', 'street', 'ул.'])
                house_col = column_map['house'] or self.guess_column(df, ['дом', 'house', 'д.'])
                
                if city_col and street_col and house_col:
                    for _, row in df.iterrows():
                        parsed = {
                            'country': 'Россия',
                            'city': str(row[city_col]).strip() if pd.notna(row[city_col]) else None,
                            'street': str(row[street_col]).strip() if pd.notna(row[street_col]) else None,
                            'house': str(row[house_col]).strip() if pd.notna(row[house_col]) else None,
                            'original': f"{row[city_col]}, {row[street_col]}, {row[house_col]}"
                        }
                        
                        # Ищем доп поля
                        corpus_col = self.guess_column(df, ['корпус', 'corpus', 'корп.'])
                        if corpus_col:
                            parsed['corpus'] = str(row[corpus_col]).strip() if pd.notna(row[corpus_col]) else None
                        
                        building_col = self.guess_column(df, ['строение', 'building', 'стр.'])
                        if building_col:
                            parsed['building'] = str(row[building_col]).strip() if pd.notna(row[building_col]) else None
                        
                        parsed_rows.append(parsed)
        
        return pd.DataFrame(parsed_rows)
    
    def find_address_columns(self, df):
        """Ищет колонки с адресами"""
        result = {
            'address': None,
            'city': None,
            'street': None,
            'house': None,
            'corpus': None,
            'building': None
        }
        
        for col in df.columns:
            col_lower = str(col).lower()
            
            if any(x in col_lower for x in ['адрес', 'address', 'addr']):
                result['address'] = col
            elif any(x in col_lower for x in ['город', 'city', 'г.', 'населенный']):
                result['city'] = col
            elif any(x in col_lower for x in ['улица', 'street', 'ул.', 'проспект']):
                result['street'] = col
            elif any(x in col_lower for x in ['дом', 'house', 'д.', 'здание']):
                result['house'] = col
            elif any(x in col_lower for x in ['корпус', 'corpus', 'корп.']):
                result['corpus'] = col
            elif any(x in col_lower for x in ['строение', 'building', 'стр.']):
                result['building'] = col
        
        return result
    
    def guess_column(self, df, keywords):
        """Угадывает колонку по ключевым словам"""
        for col in df.columns:
            col_lower = str(col).lower()
            if any(keyword in col_lower for keyword in keywords):
                return col
        return None
    
    def build_address(self, row):
        """УМНОЕ формирование адреса — убирает лишнее, оставляет нужное"""
        parts = []
        
        # 1. Город (обязательно)
        if row.get('city') and str(row['city']).strip():
            city = str(row['city']).strip()
            city = city.replace('г ', '').replace('г.', '').strip()
            parts.append(city)
        
        # 2. Улица
        if row.get('street') and str(row['street']).strip():
            street = str(row['street']).strip()
            street = street.replace('ул ', '').replace('ул.', '').replace('улица ', '')
            street = street.replace('пр-кт ', '').replace('проспект ', '')
            street = street.strip()
            parts.append(street)
        
        # 3. Дом
        if row.get('house') and str(row['house']).strip():
            house = str(row['house']).strip()
            
            # Пропускаем нулевые дома
            if house == '0' or house == '0/0' or house.lower() == 'ноль':
                return None
            
            # Обрабатываем дробные дома
            if '/' in house:
                house = house.replace('/', ' корпус ')
            
            parts.append(f"д {house}")
        
        # 4. Корпус/Строение
        if row.get('building') and str(row['building']).strip():
            building = str(row['building']).strip()
            if building != '0':
                parts.append(f"стр {building}")
        
        if row.get('corpus') and str(row['corpus']).strip():
            corpus = str(row['corpus']).strip()
            if corpus != '0':
                parts.append(f"корп {corpus}")
        
        # Если ничего не собрали - пропускаем
        if len(parts) < 2:
            return None
        
        return ', '.join(parts)
    
    def save_results(self, results):
        """Сохранение результатов прямо на рабочий стол"""
        
        # Получаем путь к рабочему столу
        desktop = os.path.join(os.path.expanduser("~"), "Desktop")
        if not os.path.exists(desktop):
            desktop = os.path.join(os.path.expanduser("~"), "OneDrive", "Рабочий стол")
        
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        
        # Сохраняем прямо на рабочий стол
        excel_file = os.path.join(desktop, f"результаты_{timestamp}.xlsx")
        csv_file = os.path.join(desktop, f"яндекс_карты_{timestamp}.csv")
        csv_file_semicolon = os.path.join(desktop, f"яндекс_карты_с_точкой_с_запятой_{timestamp}.csv")
        
        # Сохраняем Excel
        df_result = pd.DataFrame(results)
        df_result.to_excel(excel_file, index=False)
        self.log(f"📊 Excel на рабочем столе: {excel_file}")
        
        # Сохраняем CSV с запятой
        rows = []
        for i, r in enumerate(results, 1):
            lat = str(r['Широта']).replace(',', '.')
            lon = str(r['Долгота']).replace(',', '.')
            description = r['Найденный_адрес'].replace('"', '""')
            label = f"{r['Город']}, {r['Улица']}, {r['Дом']}"
            if r.get('Корпус/Строение'):
                label += f", {r['Корпус/Строение']}"
            label = label.replace('"', '""')
            rows.append(f'{lat},{lon},"{description}","{label}",{i}')
        
        with open(csv_file, 'w', encoding='utf-8-sig') as f:
            f.write('Широта,Долгота,Описание,Подпись,Номер\n')
            for row in rows:
                f.write(row + '\n')
        
        self.log(f"🗺️ CSV на рабочем столе: {csv_file}")
        
        # Сохраняем CSV с точкой с запятой
        rows_semicolon = []
        for i, r in enumerate(results, 1):
            lat = str(r['Широта']).replace(',', '.')
            lon = str(r['Долгота']).replace(',', '.')
            description = r['Найденный_адрес'].replace('"', '""')
            label = f"{r['Город']}, {r['Улица']}, {r['Дом']}"
            if r.get('Корпус/Строение'):
                label += f", {r['Корпус/Строение']}"
            label = label.replace('"', '""')
            rows_semicolon.append(f'{lat};{lon};"{description}";"{label}";{i}')
        
        with open(csv_file_semicolon, 'w', encoding='utf-8-sig') as f:
            f.write('Широта;Долгота;Описание;Подпись;Номер\n')
            for row in rows_semicolon:
                f.write(row + '\n')
        
        self.log(f"🗺️ CSV (;) на рабочем столе: {csv_file_semicolon}")
        
        messagebox.showinfo(
            "✅ Успешно",
            f"Файлы сохранены на рабочем столе:\n\n"
            f"📊 {os.path.basename(excel_file)}\n"
            f"🗺️ {os.path.basename(csv_file)}\n"
            f"🗺️ {os.path.basename(csv_file_semicolon)}"
        )
    def process(self):
        """Основная обработка — читает ЛЮБОЙ файл!"""
        try:
            self.log("="*60)
            self.log("🚀 УНИВЕРСАЛЬНАЯ ОБРАБОТКА")
            self.log("="*60)
            
            api_key = self.api_entry.get()
            file_path = self.file_entry.get()
            
            # ============ 1. ЧИТАЕМ ФАЙЛ ============
            self.log("📖 Чтение файла...")
            
            try:
                if file_path.lower().endswith('.csv'):
                    df = pd.read_csv(file_path, encoding='utf-8-sig', dtype=str)
                else:
                    df = pd.read_excel(file_path, dtype=str)
            except Exception as e:
                self.log(f"❌ Ошибка чтения: {e}")
                return
            
            self.log(f"✅ Загружено: {len(df)} строк")
            self.log(f"📋 Колонки: {', '.join(df.columns)}")
            
            # ============ 2. ПАРСИМ АДРЕСА ============
            self.log("\n🔍 ПАРСИНГ АДРЕСОВ...")
            
            addresses_df = self.parse_addresses(df)
            
            if addresses_df.empty:
                self.log("❌ Не удалось распарсить адреса!")
                return
            
            self.log(f"✅ Распарсено адресов: {len(addresses_df)}")
            
            # ============ 3. ФИЛЬТРУЕМ ============
            valid_df = addresses_df[
                addresses_df['city'].notna() & 
                addresses_df['street'].notna() & 
                addresses_df['house'].notna()
            ].copy()
            
            skipped = len(addresses_df) - len(valid_df)
            self.log(f"✅ Валидных адресов: {len(valid_df)}")
            self.log(f"⚠️ Пропущено (неполные): {skipped}")
            
            if len(valid_df) == 0:
                self.log("❌ Нет адресов для обработки!")
                return
            
            # ============ 4. ГЕОКОДИРУЕМ ============
            self.log(f"\n📍 ГЕОКОДИРОВАНИЕ {len(valid_df)} АДРЕСОВ...")
            
            results = []
            skipped_addresses = []
            start_time = time.time()

            for i, (_, row) in enumerate(valid_df.iterrows(), 1):
                if not self.processing:
                    break
                
                try:
                    # Формируем адрес
                    address = self.build_address(row)
                    
                    # Пропускаем нулевые дома
                    if not address or str(row['house']).strip() == '0':
                        skipped_addresses.append({
                            'address': row.get('original', ''),
                            'reason': 'Некорректный адрес (дом 0)'
                        })
                        continue
                    
                    # Пробуем разные варианты адреса
                    success = False
                    address_variants = [
                        address,  # Полный адрес
                        address.replace('д ', ''),  # Без "д"
                        re.sub(r'стр\s+\d+', '', address),  # Без строения
                        re.sub(r'корп\s+\d+', '', address),  # Без корпуса
                    ]
                    
                    for addr_variant in address_variants:
                        try:
                            url = f"https://geocode-maps.yandex.ru/1.x/?apikey={api_key}&geocode={addr_variant}&format=json"
                            response = requests.get(url, timeout=10)
                            data = response.json()
                            
                            found = data['response']['GeoObjectCollection']['metaDataProperty']['GeocoderResponseMetaData']['found']
                            
                            if int(found) > 0:
                                geo = data['response']['GeoObjectCollection']['featureMember'][0]['GeoObject']
                                pos = geo['Point']['pos']
                                lon, lat = map(float, pos.split())
                                
                                result = {
                                    'Исходный_адрес': row.get('original', ''),
                                    'Город': row['city'],
                                    'Улица': row['street'],
                                    'Дом': row['house'],
                                    'Корпус/Строение': row.get('building', '') or row.get('corpus', ''),
                                    'Широта': lat,
                                    'Долгота': lon,
                                    'Найденный_адрес': geo['metaDataProperty']['GeocoderMetaData']['text']
                                }
                                results.append(result)
                                success = True
                                break
                                
                        except:
                            continue
                    
                    if not success:
                        skipped_addresses.append({
                            'address': row.get('original', address),
                            'reason': 'Не найден в Яндекс.Картах'
                        })
                    
                    # Прогресс
                    if i % 5 == 0:
                        progress = 0.3 + (i / len(valid_df)) * 0.6
                        self.progress_bar.set(progress)
                        self.progress_label.configure(
                            text=f"⏳ {i}/{len(valid_df)} | ✅ {len(results)} | "
                                 f"⏭️ {len(skipped_addresses)}"
                        )
                    
                    time.sleep(1.1)
                    
                except Exception as e:
                    self.log(f"⚠️ Ошибка: {str(e)[:50]}")
                    continue
            
            # ============ 5. СОХРАНЯЕМ ============
            if results and self.processing:
                self.save_results(results)
                
                elapsed = time.time() - start_time
                self.log("="*60)
                self.log(f"🎉 ГОТОВО! ✅ {len(results)} ИЗ {len(valid_df)}")
                self.log(f"⏱️ Время: {elapsed/60:.1f} мин")
                if skipped_addresses:
                    self.log(f"⚠️ Пропущено: {len(skipped_addresses)}")
                self.log("="*60)
                
                self.progress_label.configure(text="✅ Готово!")
                self.progress_bar.set(1.0)
                
        except Exception as e:
            self.log(f"❌ Ошибка: {e}")
            messagebox.showerror("Ошибка", str(e))
        finally:
            self.processing = False
            self.start_button.configure(state="normal")
            self.stop_button.configure(state="disabled", fg_color="gray")
            self.status_label.configure(text="✅ Программа готова к работе")


# ============ ЗАПУСК ============
if __name__ == "__main__":
    app = UniversalGeocoder()
    app.mainloop()
