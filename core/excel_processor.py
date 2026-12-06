import pandas as pd
import os
import shutil
from datetime import datetime

class ExcelProcessor:
    def __init__(self, file_path):
        self.file_path = file_path
        self.df = None

    def load_data(self):
        try:
            self.df = pd.read_excel(self.file_path, engine='openpyxl', keep_default_na=False)
            self.df.columns = self.df.columns.str.strip()
            self.df = self.df.astype(str).replace('nan', '').replace('<NA>', '')
            return self.df
        except Exception as e:
            raise ValueError(f"Ошибка при чтении файла: {e}")

    def clean_basic(self):
        if self.df is None: raise ValueError("Данные не загружены.")
        initial_rows = len(self.df)
        self.df = self.df.replace(r'^\s*$', '', regex=True)
        for col in self.df.columns:
            self.df[col] = self.df[col].astype(str).str.strip()
        self.df = self.df.replace('', pd.NA)
        self.df.dropna(how="all", inplace=True)
        self.df = self.df.fillna('')
        return {"removed_empty_rows": initial_rows - len(self.df)}

    def merge_with_another_file(self, new_file_path, key_columns):
        """СРАВНЕНИЕ ФАЙЛОВ (ОПТИМИЗИРОВАНО ДЛЯ БОЛЬШИХ ТАБЛИЦ)"""
        df_new = pd.read_excel(new_file_path, engine='openpyxl', keep_default_na=False)
        df_new.columns = df_new.columns.str.strip()
        df_new = df_new.astype(str).replace('nan', '').replace('<NA>', '')

        if not all(col in df_new.columns for col in key_columns):
            raise ValueError("В загружаемом файле не хватает ключевых колонок!")

        # ФУНКЦИЯ БЫСТРОГО СОЗДАНИЯ КЛЮЧЕЙ (без перебора строк apply)
        def make_keys(df):
            # Обрабатываем пустые значения и склеиваем 3 колонки в одну строку через разделитель |
            temp_df = df[key_columns].replace('', 'ПУСТО').astype(str)
            return temp_df.agg('|'.join, axis=1)

        base_keys = make_keys(self.df)
        new_keys = make_keys(df_new)

        # 1. Ищем новые строки (которых нет в базе)
        is_new = ~new_keys.isin(base_keys)
        new_rows = df_new[is_new].copy()
        
        # Оставляем только те колонки, которые есть в базе
        common_cols = [c for c in self.df.columns if c in df_new.columns]
        new_rows = new_rows[common_cols]

        # 2. Ищем конфликты (быстрое слияние по ключам)
        # Создаем временные колонки с ключами для слияния
        df_base_temp = self.df.copy()
        df_base_temp['_temp_key'] = base_keys
        
        df_new_temp = df_new.copy()
        df_new_temp['_temp_key'] = new_keys

        # Оставляем только те строки из нового файла, которые есть в базе (пересечение)
        common_new_rows = df_new_temp[df_new_temp['_temp_key'].isin(base_keys)]
        
        # Объединяем таблицы по ключу
        merged = pd.merge(df_base_temp, common_new_rows, on='_temp_key', suffixes=('_base', '_new'))

        conflicts_list = []
        for _, row in merged.iterrows():
            changes = []
            for col in common_cols:
                if col in key_columns: continue
                
                val_base = str(row[f"{col}_base"]).strip()
                val_new = str(row[f"{col}_new"]).strip()
                
                if val_base != val_new:
                    changes.append(f"{col}: '{val_base}' → '{val_new}'")
            
            if changes:
                conflict_data = {col: row[f"{col}_new"] for col in key_columns}
                conflict_data['Что изменилось'] = "; ".join(changes)
                conflicts_list.append(conflict_data)
                
        conflicts_df = pd.DataFrame(conflicts_list) if conflicts_list else pd.DataFrame()
        
        return new_rows, conflicts_df

    def create_backup(self):
        backup_dir = os.path.join("data", "backups")
        os.makedirs(backup_dir, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(backup_dir, f"backup_{timestamp}.xlsx")
        if os.path.exists(self.file_path):
            shutil.copy2(self.file_path, backup_path)
            return backup_path
        return None

    def restore_latest_backup(self):
        backup_dir = os.path.join("data", "backups")
        if not os.path.exists(backup_dir): return False
        backups = sorted([f for f in os.listdir(backup_dir) if f.endswith('.xlsx')])
        if not backups: return False
        latest_backup = os.path.join(backup_dir, backups[-1])
        shutil.copy2(latest_backup, self.file_path)
        os.remove(latest_backup)
        return True