import pandas as pd
import numpy as np
from datetime import datetime

class DataConverter:
    def __init__(self):
        self.date_formats = [
            '%d.%m.%Y',
            '%d/%m/%Y',
            '%Y-%m-%d',
            '%d.%m.%Y %H:%M:%S',
            '%d/%m/%Y %H:%M:%S',
            '%Y-%m-%d %H:%M:%S'
        ]

    def convert_date(self, value):
        """Tarih değerini veritabanı formatına dönüştür"""
        if pd.isna(value):
            return None
        
        if isinstance(value, pd.Timestamp):
            return value.strftime('%Y-%m-%d %H:%M:%S')
        
        if isinstance(value, str):
            for fmt in self.date_formats:
                try:
                    return datetime.strptime(value, fmt).strftime('%Y-%m-%d %H:%M:%S')
                except ValueError:
                    continue
        
        return None

    def convert_numeric(self, value):
        if pd.isna(value):
            return None
        try:
            if isinstance(value, str):
                value = value.strip().replace(' ', '')
                if value.count(',') == 1 and value.count('.') >= 1:
                    value = value.replace('.', '').replace(',', '.')
                elif value.count(',') == 1:
                    value = value.replace(',', '.')
            return float(value)
        except (ValueError, TypeError):
            return None

    def convert_integer(self, value):
        """Tam sayı değerini veritabanı formatına dönüştür"""
        if pd.isna(value):
            return None
        
        try:
            if isinstance(value, str):
                value = value.replace(',', '.')
            return int(float(value))
        except (ValueError, TypeError):
            return None

    def convert_text(self, value):
        """Metin değerini veritabanı formatına dönüştür"""
        if pd.isna(value):
            return None
        
        return str(value).strip()

    def convert_boolean(self, value):
        """Boolean değeri veritabanı formatına dönüştür"""
        if pd.isna(value):
            return None
        
        if isinstance(value, bool):
            return value
        
        if isinstance(value, str):
            value = value.lower().strip()
            if value in ['true', '1', 'evet', 'e']:
                return True
            if value in ['false', '0', 'hayır', 'h']:
                return False
        
        return None

    def convert_value(self, value, data_type):
        """Değeri veritabanı tipine göre dönüştür"""
        if pd.isna(value):
            return None

        try:
            if 'TIMESTAMP' in data_type:
                return self.convert_date(value)
            elif 'INTEGER' in data_type:
                return self.convert_integer(value)
            elif 'DOUBLE PRECISION' in data_type or 'FLOAT' in data_type:
                return self.convert_numeric(value)
            elif 'BOOLEAN' in data_type:
                return self.convert_boolean(value)
            else:
                return self.convert_text(value)
        except Exception as e:
            print(f"Dönüştürme hatası: {str(e)}")
            return None

    def clean_dataframe(self, df):
        """DataFrame'i temizle ve hazırla"""
        # Boş satırları kaldır
        df = df.dropna(how='all')
        
        # Boş sütunları kaldır
        df = df.dropna(axis=1, how='all')
        
        # Sütun isimlerini temizle
        df.columns = df.columns.str.strip()
        
        return df

    def validate_data(self, df, schema):
        """Veriyi şemaya göre doğrula"""
        errors = []
        
        for column, data_type in schema.items():
            if column in df.columns:
                # Veri tipi kontrolü
                if 'INTEGER' in data_type:
                    invalid = df[column].dropna().apply(lambda x: not str(x).replace(',', '.').replace('.', '').isdigit())
                    if invalid.any():
                        errors.append(f"{column} sütununda sayısal olmayan değerler var")
                
                elif 'DOUBLE PRECISION' in data_type or 'FLOAT' in data_type:
                    invalid = df[column].dropna().apply(lambda x: not str(x).replace(',', '.').replace('.', '').isdigit())
                    if invalid.any():
                        errors.append(f"{column} sütununda sayısal olmayan değerler var")
                
                elif 'TIMESTAMP' in data_type:
                    invalid = df[column].dropna().apply(lambda x: not self.convert_date(x))
                    if invalid.any():
                        errors.append(f"{column} sütununda geçersiz tarih formatı var")
                
                elif 'VARCHAR' in data_type:
                    max_length = int(data_type.split('(')[1].split(')')[0])
                    invalid = df[column].dropna().apply(lambda x: len(str(x)) > max_length)
                    if invalid.any():
                        errors.append(f"{column} sütununda {max_length} karakterden uzun değerler var")
        
        return errors

    def prepare_for_database(self, df, schema):
        """DataFrame'i veritabanı formatına hazırla"""
        prepared_df = df.copy()
        
        for column, data_type in schema.items():
            if column in prepared_df.columns:
                prepared_df[column] = prepared_df[column].apply(lambda x: self.convert_value(x, data_type))
        
        return prepared_df 