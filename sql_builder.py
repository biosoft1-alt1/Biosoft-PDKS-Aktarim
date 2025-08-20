import re
import pandas as pd

class SQLBuilder:
    def __init__(self):
        self.maas_defaults = {
            'BITTAR': "'2099-12-31 00:00:00.000'",
            'BASTAR': "'1900-01-01 00:00:00.000'"
        }
        
        # Excel şablonu için gerekli sütun isimleri
        self.required_columns = {
            'BOLUM': ['ID', 'AD'],
            'GOREV': ['ID', 'AD'],
            'SERVIS': ['ID', 'AD'],
            'DURUM': ['ID', 'AD'],
            'FIRMA': ['ID', 'AD', 'ADRES', 'TEL1', 'TEL2', 'FAX', 'IL', 'ILCE', 'SSK', 'AKTIF', 'KODSTR'],
            'SUBE': ['ID', 'KOD', 'AD']
        }
        
        # Veri tipleri ve doğrulama kuralları
        self.data_rules = {
            'PKNO': {
                'type': 'VARCHAR',
                'length': 5,
                'required': True,
                'format': r'^\d{5}$'  # 5 haneli sayı
            },
            'TC': {
                'type': 'VARCHAR',
                'length': 11,
                'required': True,
                'format': r'^\d{11}$'  # 11 haneli sayı
            },
            'TEL': {
                'type': 'VARCHAR',
                'length': 15,
                'format': r'^\d{10,11}$'  # 10-11 haneli sayı
            },
            'EMAIL': {
                'type': 'VARCHAR',
                'length': 50,
                'format': r'^[\w\.-]+@[\w\.-]+\.\w+$'
            }
        }
        
        # Hata mesajları
        self.error_messages = []
        self.warning_messages = []
        
        # Batch işleme için ayarlar
        self.batch_size = 1000  # Varsayılan batch boyutu
        self.transaction_commands = []
        self.current_batch = []

    def validate_data_format(self, value, rule_name):
        """Veri formatını doğrula"""
        if rule_name not in self.data_rules:
            return True
            
        rule = self.data_rules[rule_name]
        
        # Boş değer kontrolü
        if value is None or str(value).strip() == '':
            if rule.get('required', False):
                self.error_messages.append(f"{rule_name} alanı boş olamaz")
                return False
            return True
            
        value_str = str(value)
        
        # Uzunluk kontrolü
        if 'length' in rule and len(value_str) > rule['length']:
            self.error_messages.append(f"{rule_name} alanı {rule['length']} karakterden uzun olamaz")
            return False
            
        # Format kontrolü
        if 'format' in rule and not re.match(rule['format'], value_str):
            self.error_messages.append(f"{rule_name} alanı geçerli formatta değil")
            return False
            
        return True

    def validate_reference_data(self, df, table_name):
        """Referans verilerini doğrula"""
        try:
            # Boş değer kontrolü
            empty_rows = df[df['AD'].isna()].index.tolist()
            if empty_rows:
                self.error_messages.append(f"{table_name} tablosunda boş AD değerleri var: Satır {empty_rows}")
                return False
                
            # Benzersiz değer kontrolü
            duplicates = df[df['AD'].duplicated()]['AD'].tolist()
            if duplicates:
                self.error_messages.append(f"{table_name} tablosunda tekrar eden değerler var: {duplicates}")
                return False
                
            # FIRMA tablosu için özel kontroller
            if table_name == 'FIRMA':
                # Telefon format kontrolü
                invalid_tel = df[~df['TEL1'].str.match(r'^\d{10,11}$', na=True)]['TEL1'].tolist()
                if invalid_tel:
                    self.warning_messages.append(f"Geçersiz telefon formatları: {invalid_tel}")
                
                # AKTIF alan kontrolü
                invalid_aktif = df[~df['AKTIF'].isin(['E', 'H'])]['AKTIF'].tolist()
                if invalid_aktif:
                    self.error_messages.append(f"Geçersiz AKTIF değerleri (E/H olmalı): {invalid_aktif}")
                    return False
            
            return True
            
        except Exception as e:
            self.error_messages.append(f"{table_name} veri doğrulama hatası: {str(e)}")
            return False

    def validate_kimlik_data(self, df):
        """KIMLIK tablosu verilerini doğrula"""
        try:
            # PKNO kontrolü
            invalid_pkno = df[~df['PKNO'].str.match(r'^\d{5}$', na=True)]['PKNO'].tolist()
            if invalid_pkno:
                self.error_messages.append(f"Geçersiz PKNO formatları (5 haneli olmalı): {invalid_pkno}")
                return False
            
            # TC Kimlik kontrolü
            invalid_tc = df[~df['TC'].str.match(r'^\d{11}$', na=True)]['TC'].tolist()
            if invalid_tc:
                self.error_messages.append(f"Geçersiz TC Kimlik formatları (11 haneli olmalı): {invalid_tc}")
                return False
            
            # Tarih formatı kontrolü
            for date_col in ['DOGUM_TARIHI', 'ISE_GIRIS_TARIHI']:
                if date_col in df.columns:
                    try:
                        pd.to_datetime(df[date_col], errors='raise')
                    except:
                        self.error_messages.append(f"Geçersiz tarih formatları: {date_col}")
                        return False
            
            return True
            
        except Exception as e:
            self.error_messages.append(f"KIMLIK veri doğrulama hatası: {str(e)}")
            return False

    def get_validation_results(self):
        """Doğrulama sonuçlarını döndür"""
        return {
            'errors': self.error_messages,
            'warnings': self.warning_messages,
            'is_valid': len(self.error_messages) == 0
        }

    def clear_validation_messages(self):
        """Doğrulama mesajlarını temizle"""
        self.error_messages = []
        self.warning_messages = []

    def validate_excel_format(self, df, table_name):
        """Excel formatını doğrula"""
        if table_name not in self.required_columns:
            raise ValueError(f"Geçersiz tablo adı: {table_name}")
            
        required = self.required_columns[table_name]
        missing = [col for col in required if col not in df.columns]
        
        if missing:
            raise ValueError(f"{table_name} sayfasında eksik sütunlar: {', '.join(missing)}")
            
        # ID sütununun 1'den başladığını kontrol et
        if not df['ID'].iloc[0] == 1:
            raise ValueError(f"{table_name} sayfasında ID değerleri 1'den başlamalıdır")
            
        # ID'lerin sıralı olduğunu kontrol et
        expected_ids = range(1, len(df) + 1)
        if not all(df['ID'] == expected_ids):
            raise ValueError(f"{table_name} sayfasında ID değerleri sıralı olmalıdır")
            
        return True

    def read_reference_data(self, df, table_name):
        """Excel'den referans verilerini oku"""
        try:
            # Format doğrulaması yap
            self.validate_excel_format(df, table_name)
            
            # Verileri oku ve dictionary'e çevir
            if table_name == 'FIRMA':
                values = df.apply(lambda row: {
                    'AD': row['AD'],
                    'ADRES': row['ADRES'],
                    'TEL1': row['TEL1'],
                    'TEL2': row['TEL2'],
                    'FAX': row['FAX'],
                    'IL': row['IL'],
                    'ILCE': row['ILCE'],
                    'SSK': row['SSK'],
                    'AKTIF': row['AKTIF'],
                    'KODSTR': row['KODSTR']
                }, axis=1).tolist()
            
            elif table_name == 'SUBE':
                values = df.apply(lambda row: {
                    'KOD': row['KOD'],
                    'AD': row['AD']
                }, axis=1).tolist()
            
            else:
                values = df['AD'].tolist()
            
            return values
            
        except Exception as e:
            raise ValueError(f"{table_name} verileri okunurken hata: {str(e)}")

    def validate_id_mapping(self, df, ref_column, ref_table):
        """ID eşleştirmelerini doğrula"""
        if ref_column not in df.columns:
            raise ValueError(f"'{ref_column}' sütunu bulunamadı")
            
        # Boş olmayan değerleri kontrol et
        non_null = df[ref_column].dropna()
        
        # ID'lerin geçerli olduğunu kontrol et
        invalid_ids = non_null[~non_null.isin(range(1, len(non_null) + 1))]
        if not invalid_ids.empty:
            raise ValueError(f"{ref_table} için geçersiz ID'ler bulundu: {invalid_ids.tolist()}")
            
        return True

    def build_insert_query(self, table_name, columns, values):
        """INSERT sorgusu oluştur"""
        if not columns or not values:
            return None
        
        query = f"INSERT INTO {table_name} ({', '.join(columns)}) VALUES ({', '.join(values)});"
        return query

    def build_reference_insert(self, table_name, values):
        """Referans tabloları için SQL komutları oluştur"""
        sql_commands = []
        
        # Önce mevcut kayıtları sil
        sql_commands.append(f"DELETE FROM {table_name};")
        
        # FIRMA tablosu için özel işlem
        if table_name == 'FIRMA':
            for i, firma in enumerate(values, start=1):
                # Firma değerlerini al veya varsayılan değer kullan
                ad = self.escape_string(firma.get('AD', ''))
                adres = self.escape_string(firma.get('ADRES', ''))
                tel1 = self.escape_string(firma.get('TEL1', ''))
                tel2 = self.escape_string(firma.get('TEL2', ''))
                fax = self.escape_string(firma.get('FAX', ''))
                il = self.escape_string(firma.get('IL', ''))
                ilce = self.escape_string(firma.get('ILCE', ''))
                ssk = self.escape_string(firma.get('SSK', ''))
                aktif = self.escape_string(firma.get('AKTIF', 'E'))  # Varsayılan 'E' (Evet)
                kodstr = self.escape_string(firma.get('KODSTR', ''))
                
                sql = f"""
                INSERT INTO FIRMA (
                    KOD, AD, ADRES, TEL1, TEL2, FAX, 
                    IL, ILCE, SSK, AKTIF, KODSTR
                ) VALUES (
                    {i}, {ad}, {adres}, {tel1}, {tel2}, {fax},
                    {il}, {ilce}, {ssk}, {aktif}, {kodstr}
                );"""
                sql_commands.append(sql)
        
        # SUBE tablosu için özel işlem
        elif table_name == 'SUBE':
            for i, sube in enumerate(values, start=1):
                ad = self.escape_string(sube.get('AD', ''))
                kod = self.escape_string(sube.get('KOD', str(i).zfill(3)))  # Varsayılan 001, 002, ...
                
                sql = f"""
                INSERT INTO SUBE (ID, KOD, AD)
                VALUES ({i}, {kod}, {ad});"""
                sql_commands.append(sql)
        
        # Diğer referans tablolar için standart işlem
        else:
            for i, value in enumerate(values, start=1):
                escaped_value = self.escape_string(value)
                if table_name in ['BOLUM', 'GOREV', 'SERVIS', 'DURUM']:
                    sql = f"INSERT INTO {table_name} (KOD, AD) VALUES ({i}, {escaped_value});"
                    sql_commands.append(sql)
        
        return sql_commands

    def build_maas_insert(self, pkno, ucret):
        """MAAS tablosu için INSERT sorgusu oluştur"""
        return f"""
        INSERT INTO MAAS (ID, PKNO, BASTAR, BITTAR, UCRET)
        VALUES (
            (SELECT COALESCE(MAX(ID), 0) + 1 FROM MAAS),
            '{pkno}',
            {self.maas_defaults['BASTAR']},
            {self.maas_defaults['BITTAR']},
            {ucret}
        );"""

    def build_select_query(self, table_name, columns=None, where_clause=None):
        """SELECT sorgusu oluştur"""
        if columns is None:
            columns = ['*']
        
        query = f"SELECT {', '.join(columns)} FROM {table_name}"
        
        if where_clause:
            query += f" WHERE {where_clause}"
        
        query += ";"
        return query

    def build_update_query(self, table_name, set_clause, where_clause):
        """UPDATE sorgusu oluştur"""
        if not set_clause or not where_clause:
            return None
        
        query = f"UPDATE {table_name} SET {set_clause} WHERE {where_clause};"
        return query

    def build_delete_query(self, table_name, where_clause):
        """DELETE sorgusu oluştur"""
        if not where_clause:
            return None
        
        query = f"DELETE FROM {table_name} WHERE {where_clause};"
        return query

    def escape_string(self, value):
        """String değerini SQL için escape et"""
        if value is None or value == '':
            return 'NULL'
        # Tek tırnak karakterini iki tek tırnak yaparak escape et
        escaped_value = str(value).replace("'", "''")
        return f"'{escaped_value}'"

    def format_value(self, value, data_type):
        """Değeri veritabanı tipine göre formatla"""
        if value is None:
            return 'NULL'
        
        try:
            if 'INTEGER' in data_type:
                return str(int(float(str(value))))
            elif 'DOUBLE PRECISION' in data_type or 'FLOAT' in data_type:
                return str(float(str(value).replace(',', '.')))
            elif 'TIMESTAMP' in data_type:
                return f"'{value}'"
            elif 'VARCHAR' in data_type or 'CHAR' in data_type:
                return self.escape_string(value)
            else:
                return self.escape_string(value)
        except Exception as e:
            print(f"Değer formatlama hatası: {str(e)}")
            return 'NULL'

    def build_where_clause(self, conditions):
        """WHERE koşullarını oluştur"""
        if not conditions:
            return None
        
        return ' AND '.join(conditions)

    def build_set_clause(self, updates):
        """SET koşullarını oluştur"""
        if not updates:
            return None
        
        return ', '.join(updates)

    def start_transaction(self):
        """Transaction başlat"""
        return "START TRANSACTION;"
        
    def commit_transaction(self):
        """Transaction'ı onayla"""
        return "COMMIT;"
        
    def rollback_transaction(self):
        """Transaction'ı geri al"""
        return "ROLLBACK;"
        
    def add_to_batch(self, sql_command):
        """SQL komutunu batch'e ekle"""
        self.current_batch.append(sql_command)
        if len(self.current_batch) >= self.batch_size:
            self.flush_batch()
            
    def flush_batch(self):
        """Mevcut batch'i transaction_commands'a ekle ve temizle"""
        if self.current_batch:
            self.transaction_commands.extend(self.current_batch)
            self.current_batch = []
            
    def build_transaction(self, sql_commands):
        """Transaction için SQL komutlarını oluştur"""
        transaction = []
        
        # Transaction başlat
        transaction.append(self.start_transaction())
        
        # Her bir komutu batch olarak işle
        for command in sql_commands:
            self.add_to_batch(command)
        
        # Son batch'i temizle
        self.flush_batch()
        
        # Tüm komutları ekle
        transaction.extend(self.transaction_commands)
        
        # Transaction'ı tamamla
        transaction.append(self.commit_transaction())
        
        # Temizlik yap
        self.transaction_commands = []
        
        return transaction
        
    def build_batch_insert(self, table_name, values, batch_size=None):
        """Toplu INSERT komutları oluştur"""
        if batch_size:
            self.batch_size = batch_size
            
        sql_commands = []
        current_batch = []
        
        # Önce DELETE komutu
        sql_commands.append(f"DELETE FROM {table_name};")
        
        # Her bir değer için INSERT komutu oluştur
        for i, value in enumerate(values, start=1):
            if table_name == 'FIRMA':
                command = self.build_firma_insert(i, value)
            elif table_name == 'SUBE':
                command = self.build_sube_insert(i, value)
            elif table_name == 'MAAS':
                command = self.build_maas_insert(value['PKNO'], value['UCRET'])
            else:
                command = self.build_reference_insert(table_name, [value])[0]
                
            current_batch.append(command)
            
            # Batch boyutuna ulaşıldığında SQL'e ekle
            if len(current_batch) >= self.batch_size:
                sql_commands.extend(current_batch)
                current_batch = []
                
        # Kalan batch'i ekle
        if current_batch:
            sql_commands.extend(current_batch)
            
        return sql_commands
        
    def build_firma_insert(self, id, firma):
        """FIRMA tablosu için INSERT komutu oluştur"""
        return f"""
        INSERT INTO FIRMA (
            KOD, AD, ADRES, TEL1, TEL2, FAX, 
            IL, ILCE, SSK, AKTIF, KODSTR
        ) VALUES (
            {id},
            {self.escape_string(firma.get('AD', ''))},
            {self.escape_string(firma.get('ADRES', ''))},
            {self.escape_string(firma.get('TEL1', ''))},
            {self.escape_string(firma.get('TEL2', ''))},
            {self.escape_string(firma.get('FAX', ''))},
            {self.escape_string(firma.get('IL', ''))},
            {self.escape_string(firma.get('ILCE', ''))},
            {self.escape_string(firma.get('SSK', ''))},
            {self.escape_string(firma.get('AKTIF', 'E'))},
            {self.escape_string(firma.get('KODSTR', ''))}
        );"""
        
    def build_sube_insert(self, id, sube):
        """SUBE tablosu için INSERT komutu oluştur"""
        return f"""
        INSERT INTO SUBE (ID, KOD, AD)
        VALUES (
            {id},
            {self.escape_string(sube.get('KOD', str(id).zfill(3)))},
            {self.escape_string(sube.get('AD', ''))}
        );""" 