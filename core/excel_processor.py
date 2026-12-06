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
            
            # ЖЕСТКОЕ ИСПРАВЛЕНИЕ: Делаем всё строками и меняем NaN на пустоту
            self.df = self.df.astype(str)
            self.df = self.df.replace('nan', '')
            self.df = self.df.replace('<NA>', '')
            self.df = self.df.replace('None', '')
            
            return self.df
        except Exception as e:
            raise ValueError(f"Ошибка при чтении файла: {e}")

    def clean_basic(self):
        if self.df is None:
            raise ValueError("Данные не загружены.")
        
        initial_rows = len(self.df)
        # Заменяем пустые строки на пустоту
        self.df = self.df.replace(r'^\s*$', '', regex=True)
        
        for col in self.df.columns:
            self.df[col] = self.df[col].astype(str).str.strip()
            
        # Удаляем строки, где вообще нет данных
        self.df = self.df.replace('', pd.NA)
        self.df.dropna(how="all", inplace=True)
        self.df = self.df.fillna('')

        return {"removed_empty_rows": initial_rows - len(self.df)}

    def merge_with_another_file(self, new_file_path, key_columns):
        df_new = pd.read_excel(new_file_path, engine='openpyxl', keep_default_na=False)
        df_new.columns = df_new.columns.str.strip()
        
        # Та же чистка для нового файла
        df_new = df_new.astype(str)
        df_new = df_new.replace('nan', '')
        df_new = df_new.replace('<NA>', '')
        
        if not all(col in df_new.columns for col in key_columns):
            raise ValueError("В загружаемом файле не хватает ключевых колонок!")

        def get_key(row):
            return tuple(str(row[col]).strip() if str(row[col]).strip() != '' else "ПУСТО" for col in key_columns)

        existing_keys = set(self.df.apply(get_key, axis=1))
        is_new = ~df_new.apply(get_key, axis=1).isin(existing_keys)
        new_rows = df_new[is_new].copy()

        common_cols = [c for c in self.df.columns if c in df_new.columns]
        new_rows = new_rows[common_cols]

        is_existing = df_new.apply(get_key, axis=1).isin(existing_keys)
        existing_in_new = df_new[is_existing].copy()
        
        conflicts_list = []
        base_dict = {get_key(row): row for _, row in self.df.iterrows()}
        
        for _, new_row in existing_in_new.iterrows():
            k = get_key(new_row)
            base_row = base_dict.get(k)
            
            if base_row is not None:
                changes = []
                for col in common_cols:
                    if col in key_columns: continue
                    
                    val_base = str(base_row[col]).strip()
                    val_new = str(new_row[col]).strip()
                    
                    if val_base != val_new:
                        changes.append(f"{col}: '{val_base}' → '{val_new}'")
                
                if changes:
                    conflict_data = {col: new_row[col] for col in key_columns}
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