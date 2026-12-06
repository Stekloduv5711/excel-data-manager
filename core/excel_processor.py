# core/excel_processor.py
import pandas as pd

class ExcelProcessor:
    def __init__(self, file_path):
        self.file_path = file_path
        self.df = None

    def load_data(self):
        try:
            self.df = pd.read_excel(self.file_path, engine='openpyxl')
            self.df.columns = self.df.columns.str.strip()
            return self.df
        except Exception as e:
            raise ValueError(f"Ошибка при чтении файла: {e}")

    def clean_basic(self):
        if self.df is None:
            raise ValueError("Данные не загружены.")
        
        initial_rows = len(self.df)
        
        # 1. Удаляем ТОЛЬКО полностью пустые строки
        self.df.dropna(how="all", inplace=True)
        removed_empty = initial_rows - len(self.df)
        
        # 2. Убираем пробелы по краям в текстовых колонках
        for col in self.df.select_dtypes(include=["object"]).columns:
            self.df[col] = self.df[col].astype(str).str.strip()
            self.df[col] = self.df[col].replace('nan', pd.NA)

        return {"removed_empty_rows": removed_empty}

    def find_incomplete_rows(self):
        """
        Находит строки, где есть хоть какие-то данные, 
        но некоторые ячейки пустые (требуют заполнения).
        """
        if self.df is None:
            return None
        
        # Выбираем строки, где есть хотя бы один NaN (но не все)
        # how="any" - если хотя бы один пустой, но how="all" мы уже удалили
        incomplete_mask = self.df.isnull().any(axis=1) & ~self.df.isnull().all(axis=1)
        incomplete_rows = self.df[incomplete_mask]
        
        return incomplete_rows

    def find_duplicates(self, columns_to_check: list):
        if self.df is None:
            return None
            
        missing_cols = [col for col in columns_to_check if col not in self.df.columns]
        if missing_cols:
            raise ValueError(f"В файле не найдены колонки: {missing_cols}")

        duplicates = self.df[self.df.duplicated(subset=columns_to_check, keep=False)]
        return duplicates

    def remove_duplicates(self, columns_to_check: list):
        if self.df is None:
            return None
        
        initial_rows = len(self.df)
        self.df.drop_duplicates(subset=columns_to_check, keep='first', inplace=True)
        removed_dups = initial_rows - len(self.df)
        
        return {"removed_duplicates": removed_dups}

    def export_to_excel(self, output_path):
        if self.df is not None:
            self.df.to_excel(output_path, index=False, engine='openpyxl')
            return True
        return False