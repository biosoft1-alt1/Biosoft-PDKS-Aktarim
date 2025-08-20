import pandas as pd
import re
import logging
from datetime import datetime

# Loglama ayarları
logging.basicConfig(
    filename='varchar_issues.log',
    level=logging.WARNING,
    format='%(asctime)s - %(message)s'
)

class ReferenceTableHandler:
    def __init__(self, df, filters, column_mapping):
        self.df = df
        self.filters = filters
        self.column_mapping = column_mapping

    def format_value(self, value, data_type):
        """Değeri veritabanı tipine uygun formata dönüştür"""
        if pd.isna(value):
            return "''" if 'VARCHAR' in data_type else 'NULL'
        
        if 'VARCHAR' in data_type:
            value = str(value).strip().replace("'", "''")
            max_length = int(re.search(r'\((\d+)\)', data_type).group(1))
            if len(value) > max_length:
                logging.warning(f"Değer kısaltıldı: {value} -> {value[:max_length]}")
                value = value[:max_length]
            return f"'{value}'"
        
        return str(value)

    def get_selected_column(self):
        """Seçili Excel sütununu bul"""
        for field, mapping in self.column_mapping.items():
            combo = self.filters.get(field)
            if combo and combo.currentText() != "Sütun Seçin":
                return combo.currentText()
        raise ValueError("Sütun seçilmedi!")

    def generate_sql(self, table_name):
        """Referans tablo için SQL komutlarını oluştur"""
        try:
            sql_commands = [f"DELETE FROM {table_name};"]
            
            # Excel sütununu bul
            excel_column = self.get_selected_column()
            
            if table_name == 'FIRMA':
                # FIRMA tablosu için benzersiz değerleri al
                unique_values = pd.unique(self.df[excel_column].dropna())
                
                # Her benzersiz firma için SQL oluştur
                for i, value in enumerate(unique_values, 1):
                    sql = f"INSERT INTO {table_name} (KOD, AD, ADRES, TEL1, TEL2, FAX, IL, ILCE, SSK, AKTIF, KODSTR) "
                    sql += f"VALUES ({i}, {self.format_value(value, 'VARCHAR(50)')}, '', '', '', '', '', '', '', 'E', '');"
                    sql_commands.append(sql)
            else:
                # Diğer referans tablolar için benzersiz değerleri al
                unique_values = pd.unique(self.df[excel_column].dropna())
                
                # Her benzersiz değer için SQL oluştur
                for i, value in enumerate(unique_values, 1):
                    if table_name == 'SUBE':
                        sql = f"INSERT INTO {table_name} (ID, KOD, AD) "
                        sql += f"VALUES ({i}, {self.format_value(str(i), 'VARCHAR(20)')}, {self.format_value(value, 'VARCHAR(100)')});"
                    else:
                        sql = f"INSERT INTO {table_name} (KOD, AD) "
                        sql += f"VALUES ({i}, {self.format_value(value, 'VARCHAR(30)')});"
                    sql_commands.append(sql)
            
            return sql_commands
            
        except Exception as e:
            logging.error(f"SQL oluşturma hatası: {str(e)}")
            return []
            
        def parse_maas(value):
            """
            Excel'den gelen maaş bilgisini Firebird'e uygun float formatına çevir.
            Nokta ondalık ayırıcı olmalı. Binlik ayırıcı varsa kaldırılır.
            """
            if pd.isna(value):
                return 0.0
            value_str = str(value).strip().replace(' ', '')
            # Binlik ayırıcıları kaldır: 22.104,67 veya 22,104.67 gibi
            if value_str.count(',') == 1 and value_str.count('.') >= 1:
                # "22.104,67" -> "22104.67"
                value_str = value_str.replace('.', '').replace(',', '.')
            elif value_str.count(',') == 1:
                # "22104,67" -> "22104.67"
                value_str = value_str.replace(',', '.')
            # Eğer zaten doğru formatta ise bırak
            try:
                return float(value_str)
            except Exception:
                return 0.0  # Hatalıysa sıfır yap

class KimlikTableHandler:
    def __init__(self, df, filters, column_mapping):
        self.df = df
        self.filters = filters
        self.column_mapping = column_mapping
        # Referans tablo değer-ID eşleştirmeleri
        self.reference_mappings = {
            'GRUP': {},
            'SERVIS': {},
            'BOLUM': {},
            'DURUM': {},
            'GOREV': {},
            'SIRKET': {},  # FIRMA tablosu için eşleştirme
            'SUBE': {}     # SUBE tablosu için eşleştirme ekle
        }
        self.load_reference_mappings()
        
        # Alan kısaltma kuralları
        self.shortening_rules = {
            'ADRES': {
                'Sokak': 'Sk.',
                'Cadde': 'Cd.',
                'Mahalle': 'Mh.',
                'Apartman': 'Apt.',
                'Numara': 'No.',
                'Daire': 'D.',
                'Kat': 'K.',
                'Blok': 'Bl.'
            },
            'GOREV': {
                'Yönetici': 'Yön.',
                'Müdür': 'Müd.',
                'Yardımcı': 'Yrd.',
                'Uzman': 'Uzm.',
                'Sorumlu': 'Sor.',
                'Temsilci': 'Tem.'
            }
        }
        
        # Tüm KIMLIK tablosu alanları
        self.all_fields = [
            'PS', 'PKNO', 'GRUP', 'SERVIS', 'SIRKET', 'BOLUM', 'DURUM', 'GOREV',
            'IGTARIH', 'ICTARIH', 'MAAS', 'NSUCRET', 'MSUCRET', 'EMAAS', 'DYER',
            'DTARIH', 'IL', 'ILCE', 'CINSIYET', 'CILTNO', 'KSIRANO', 'SAYFANO',
            'NCVTAR', 'NCVNED', 'KAYITNO', 'VYER', 'BABAAD', 'ANAAD', 'MEDHAL',
            'ASDURUM', 'KGB', 'UYRUK', 'ESINIF', 'EVILILCE', 'EBELGENO', 'EVTAR',
            'EKC', 'AYNO', 'ELBNO', 'KULIZIN', 'CCKSAY', 'EGTDURUM', 'YDIL',
            'EVTEL', 'UALAN', 'SSKNO', 'UKNO', 'BHNO', 'VKNO', 'ICIKSEBEB',
            'RESIM', 'GYUCRET', 'GYEMUCRET', 'GSM', 'ADRES', 'AD', 'SOYAD',
            'SICILNO', 'ESDRM', 'TERMPASS', 'TERMCARDNO', 'ILKGIRTAR', 'SGKTUR', 'SUBE'
        ]

    def load_reference_mappings(self):
        """Referans tablolarındaki değer-ID eşleştirmelerini yükle"""
        try:
            for field in self.reference_mappings.keys():
                for excel_field, db_fields in self.column_mapping.items():
                    if field in db_fields:
                        combo = self.filters.get(excel_field)
                        if combo and combo.currentText() != "Sütun Seçin":
                            excel_col = combo.currentText()
                            if excel_col in self.df.columns:
                                # Benzersiz değerleri al ve ID'lerle eşleştir
                                unique_values = pd.unique(self.df[excel_col].dropna())
                                # Değerleri sözlüğe ekle
                                for value in unique_values:
                                    value_str = str(value).strip()
                                    # Eğer değer zaten varsa, mevcut ID'yi kullan
                                    if value_str not in self.reference_mappings[field]:
                                        # Yeni ID oluştur (mevcut en büyük ID + 1)
                                        next_id = len(self.reference_mappings[field]) + 1
                                        self.reference_mappings[field][value_str] = next_id
                                logging.info(f"{field} eşleştirmeleri: {self.reference_mappings[field]}")
                                
                                # SUBE tablosu için özel işlem - ID'yi doğrudan kullan
                                if field == 'SUBE':
                                    self.reference_mappings[field] = {
                                        str(value).strip(): i 
                                        for i, value in enumerate(unique_values, 1)
                                    }
                                    logging.info(f"SUBE eşleştirmeleri: {self.reference_mappings[field]}")
        except Exception as e:
            logging.error(f"Referans tablo eşleştirme hatası: {str(e)}")

    def clean_turkish_chars(self, text):
        """Türkçe karakterleri temizle"""
        tr_chars = {
            'ı': 'i', 'ğ': 'g', 'ü': 'u', 'ş': 's', 'ö': 'o', 'ç': 'c',
            'İ': 'I', 'Ğ': 'G', 'Ü': 'U', 'Ş': 'S', 'Ö': 'O', 'Ç': 'C'
        }
        for tr_char, eng_char in tr_chars.items():
            text = text.replace(tr_char, eng_char)
        return text

    def apply_shortening_rules(self, value, field):
        """Alan bazında kısaltma kuralları uygula"""
        if not value or pd.isna(value):
            return value
            
        value = str(value)
        
        # Alan için özel kısaltma kuralları varsa uygula
        if field in self.shortening_rules:
            for full, short in self.shortening_rules[field].items():
                value = value.replace(full, short)
        
        # İsim alanları için özel işlem
        if field in ['AD', 'SOYAD', 'BABAAD', 'ANAAD']:
            names = value.split()
            if len(names) > 2:  # İkiden fazla kelime varsa
                # İlk ismi kısalt, diğerlerini birleştir
                value = f"{names[0][0]}.{' '.join(names[1:])}"
        
        return value

    def format_varchar_value(self, value, field, max_length):
        """VARCHAR değerlerini formatlama ve temizleme"""
        if value is None or pd.isna(value):
            if field == 'UKNO':
                return "'           '"  # 11 boşluk
            if field in ['EVTEL', 'GSM']:
                return "'(   )         '"  # Telefon formatı
            return "NULL"
        
        # Değeri stringe çevir ve boşlukları temizle
        value = str(value).strip()
        
        # Kısaltma kurallarını uygula
        value = self.apply_shortening_rules(value, field)
        
        # Özel karakterleri temizle (SQL injection koruması)
        value = value.replace("'", "''")
        
        # Maksimum uzunluğu kontrol et
        original_length = len(value)
        if original_length > max_length:
            # Kısaltma işlemi
            value = value[:max_length]
            
            # Loglama
            logging.warning(
                f"Alan: {field}\n"
                f"Orijinal değer ({original_length} karakter): {value}\n"
                f"Kısaltılmış değer ({len(value)} karakter): {value}\n"
                f"Maksimum uzunluk: {max_length}"
            )
        
        return f"'{value}'"

    def get_current_row_value(self, field):
        """Mevcut satırdaki değeri al"""
        try:
            for excel_field, db_fields in self.column_mapping.items():
                if field in db_fields:
                    combo = self.filters.get(excel_field)
                    if combo and combo.currentText() != "Sütun Seçin":
                        excel_col = combo.currentText()
                        if excel_col in self.df.columns:
                            return self.df[excel_col].iloc[self._current_row_index]
            return None
        except Exception as e:
            logging.error(f"Değer alma hatası ({field}): {str(e)}")
            return None

    def format_value(self, value, field, data_type):
        """Değeri veritabanı tipine uygun formata dönüştür"""
        try:
            # ESDRM için özel kontrol - Bu alan NOT NULL
            if field == 'ESDRM':
                if pd.isna(value) or value == '' or value is None:
                    return "-1"  # Varsayılan değer artık -1
                try:
                    val = int(float(str(value)))
                    # ESDRM 0, 1 veya -1 olabilir
                    if val not in [0, 1, -1]:
                        val = -1  # Geçersiz değerler için varsayılan -1
                    return str(val)
                except:
                    return "-1"  # Sayısal değer değilse varsayılan -1

            # Boş değer kontrolü
            if pd.isna(value):
                # Zorunlu alanlar için varsayılan değerler
                if field == 'PS':
                    raise ValueError("PS (Personel No) boş olamaz!")
                # ESDRM kontrolü yukarıda yapıldığı için burada yapmaya gerek yok
                if field == 'GSM':
                    return "'(   )         '"  # GSM için boş format
                if field == 'UKNO':
                    return "'           '"  # 11 boşluk
                if field == 'EVTEL':
                    return "'(   )         '"  # Telefon formatı
                if field == 'MAAS':
                    return "0"  # Maaş için varsayılan değer
                return "NULL"
            
            # GSM alanı için özel format (boşluk ve çizgileri kaldır)
            if field == 'GSM':
                cleaned = str(value).replace(' ', '').replace('-', '').replace('_', '').replace('(', '').replace(')', '')
                # Başında 0 varsa kaldır
                if cleaned.startswith('0'):
                    cleaned = cleaned[1:]
                
                # 10 haneli telefon numarası formatı
                if len(cleaned) >= 10:
                    formatted_gsm = f"({cleaned[:3]}){cleaned[3:6]} {cleaned[6:8]} {cleaned[8:10]}"
                    return f"'{formatted_gsm}'"
                return f"'{cleaned}'"
            
            # Medeni hal için özel kontrol
            if field == 'MEDHAL':
                if pd.isna(value):
                    return "'Bekar'"  # Varsayılan değer
                value = str(value).strip().upper()
                if value not in ['EVLİ', 'BEKAR', 'DUL']:
                    return "'Bekar'"  # Geçersiz değer için varsayılan
                return f"'{value}'"

            # Uyruk için özel kontrol
            if field == 'UYRUK':
                if pd.isna(value):
                    return "'T.C'"  # Varsayılan değer
                value = str(value).strip().upper()
                if value not in ['T.C', 'K.K.T.C', 'DİĞER']:
                    return "'T.C'"  # Geçersiz değer için varsayılan
                return f"'{value}'"

            # SGK türü için özel kontrol
            if field == 'SGKTUR':
                if pd.isna(value):
                    return "'4A'"  # Varsayılan değer
                value = str(value).strip().upper()
                if value not in ['4A', '4B', '4C']:
                    return "'4A'"  # Geçersiz değer için varsayılan
                return f"'{value}'"

            # Referans tablo alanları için ID eşleştirmesi
            if field in self.reference_mappings:
                if pd.isna(value):
                    return "NULL"
                value_str = str(value).strip()
                if value_str in self.reference_mappings[field]:
                    return str(self.reference_mappings[field][value_str])
                logging.warning(f"{field} için eşleşme bulunamadı: {value_str}")
                return "NULL"
            
            # VARCHAR işleme
            if 'VARCHAR' in data_type:
                max_length = int(data_type.split('(')[1].split(')')[0])
                
                # Boş değer kontrolü
                if value is None or pd.isna(value) or str(value).strip() == '':
                    if field == 'UKNO':
                        return "'           '"  # 11 boşluk
                    if field in ['EVTEL', 'GSM']:
                        return "'(   )         '"  # Telefon formatı
                    return "NULL"
                
                # String temizleme ve güvenli hale getirme
                value = str(value).strip().replace("'", "''")
                
                # Adres alanı için özel işlem
                if field == 'ADRES':
                    if pd.isna(value) or str(value).strip() == '':
                        return "NULL"
                    
                    address = str(value).strip()
                    original_length = len(address)
                    
                    # Adres kısaltma kuralları - Daha kapsamlı ve etkili
                    replacements = {
                        'MAHALLESİ': 'MAH.',
                        'MAHALLESI': 'MAH.',
                        'MAHALLE': 'MAH.',
                        'MAH ': 'M.',
                        'SOKAK': 'SK.',
                        'SOKAGI': 'SK.',
                        'SOKAĞ': 'SK.',
                        'SOK ': 'S.',
                        'SOK.': 'S.',
                        'CADDESİ': 'CD.',
                        'CADDE': 'CD.',
                        'CAD.': 'C.',
                        'CAD ': 'C.',
                        'APARTMAN': 'APT.',
                        'APARTMANI': 'APT.',
                        'APT ': 'A.',
                        'DAİRE': 'D.',
                        'DAIRE': 'D.',
                        'DAİRE NO': 'D.',
                        'DAIRE NO': 'D.',
                        'BLOK': 'BL.',
                        'BLOK NO': 'BL.',
                        'BL ': 'B.',
                        'İÇ KAPI NO': 'İÇ K.NO',
                        'İÇ KAPI': 'İÇ K.',
                        'DIŞ KAPI NO': 'D.K.NO',
                        'DIŞ KAPI': 'D.K.',
                        'NUMARA': 'NO.',
                        'NO ': 'N.',
                        'MEVKII': 'MEV.',
                        'MEVKİ': 'MEV.',
                        'BULVAR': 'BLV.',
                        'BULVARI': 'BLV.',
                        'BİNASI': 'BIN.',
                        'BINASI': 'BIN.',
                        'KOOPERATIF': 'KOOP.',
                        'KOOPERATİF': 'KOOP.',
                        'KAPI NO': 'K.NO',
                        'KATI': 'K.',
                        'KAT': 'K.',
                        'MERKEZ': 'MRK.',
                        'İSTANBUL': 'İST.',
                        'ANKARA': 'ANK.',
                        'İZMİR': 'İZM.',
                        'KONYA': 'KNY.',
                        'ANTALYA': 'ANT.',
                        'BURSA': 'BRS.',
                        'ADANA': 'ADN.',
                        'SAMSUN': 'SMS.',
                        'TRABZON': 'TRB.',
                        'ŞANLIURFA': 'URFA',
                        'GAZİANTEP': 'GZT.',
                        'DİYARBAKIR': 'DYB.',
                        'ÇANKAYA': 'ÇNK.',
                        'SELÇUKLU': 'SLÇ.',
                        'MERAM': 'MRM.',
                        'KARATAY': 'KRT.'
                    }
                    
                    # Adresi büyük harfe çevir
                    address = address.upper()
                    
                    # Kısaltmaları uygula
                    for old, new in replacements.items():
                        address = address.replace(old, new)
                    
                    # Fazla boşlukları temizle
                    address = ' '.join(address.split())
                    
                    # Nokta ve virgüllerden sonra fazla boşlukları kaldır
                    address = re.sub(r'[.,;] +', lambda m: m.group(0)[0] + ' ', address)
                    
                    # Gereksiz "NO:" gibi ifadeleri kaldır
                    address = address.replace('NO:', 'N.').replace('NO :', 'N.')
                    
                    # Tek tırnak işaretlerini SQL için escape et
                    address = address.replace("'", "''")
                    
                    # 75 karakteri aşıyorsa kelime kelime kısalt
                    if len(address) > 75:
                        words = address.split()
                        shortened = []
                        current_length = 0
                        
                        for word in words:
                            if current_length + len(word) + 1 <= 74:  # +1 boşluk için
                                shortened.append(word)
                                current_length += len(word) + 1
                            else:
                                break
                        
                        address = ' '.join(shortened)
                    
                    # Son kontrol - kesinlikle 75 karakteri aşmamalı
                    if len(address) > 75:
                        address = address[:75]
                    
                    # Log dosyasına yaz
                    if original_length > 75:
                        with open('uzun_adresler.txt', 'a', encoding='utf-8') as f:
                            f.write(f"\nTarih: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                            f.write(f"Orijinal Adres ({original_length} karakter):\n{value}\n")
                            f.write(f"Kısaltılmış Adres ({len(address)} karakter):\n{address}\n")
                            f.write("-" * 80 + "\n")
                    
                    return f"'{address}'"
                
                # GSM özel formatı
                if field == 'GSM' and value:
                    cleaned = str(value).replace(' ', '').replace('-', '').replace('_', '').replace('(', '').replace(')', '')
                    # Başında 0 varsa kaldır
                    if cleaned.startswith('0'):
                        cleaned = cleaned[1:]
                    
                    # 10 haneli telefon numarası formatı
                    if len(cleaned) >= 10:
                        formatted_gsm = f"({cleaned[:3]}){cleaned[3:6]} {cleaned[6:8]} {cleaned[8:10]}"
                        return f"'{formatted_gsm}'"
                    return f"'{cleaned}'"
                
                # PKNO özel formatı
                if field == 'PKNO':
                    try:
                        value = str(int(float(str(value)))).zfill(5)
                    except:
                        value = '00000'
                
                # Uzunluk kontrolü ve kırpma
                if len(value) > max_length:
                    value = value[:max_length]
                    logging.warning(f"{field} değeri çok uzun, kırpıldı: {value}")
                
                return f"'{value}'"
            
            # SMALLINT işleme
            if 'SMALLINT' in data_type:
                if field == 'ESDRM':
                    try:
                        val = int(float(str(value)))
                        # ESDRM 0, 1 veya -1 olabilir
                        if val not in [0, 1, -1]:
                            val = -1  # Geçersiz değerler için varsayılan -1
                        return str(val)
                    except:
                        return "-1"  # Varsayılan değer
                else:
                    try:
                        val = int(float(str(value)))
                        return str(val)
                    except:
                        return "0"  # Diğer SMALLINT alanlar için varsayılan
            
            # INTEGER işleme
            if 'INTEGER' in data_type:
                try:
                    val = int(float(str(value)))
                    if field in ['KULIZIN', 'CCKSAY']:
                        return str(val) if val != 0 else "0"
                    return str(val)
                except:
                    return "NULL"
            
            # DOUBLE PRECISION işleme
            if 'DOUBLE PRECISION' in data_type:
                try:
                    # Maaş ve ücret alanları için özel işlem
                    if field in ['MAAS', 'NSUCRET', 'MSUCRET', 'EMAAS', 'GYUCRET', 'GYEMUCRET']:
                        # YENİ: parse_maas fonksiyonu ile dönüştür
                        val = parse_maas(value)
                        logging.info(f"MAAS dönüşümü: Orijinal={value}, Son={val}")
                        return str(val)
                    else:
                        val = float(str(value).replace(',', '.'))
                        return str(val) if val != 0 else "NULL"
                except Exception as e:
                    logging.error(f"Maaş dönüşüm hatası: {str(e)} - Değer: {value}")
                    if field == 'MAAS':
                        return "0"  # Maaş için varsayılan değer
                    return "NULL"
          
            # TIMESTAMP işleme
            if 'TIMESTAMP' in data_type:
                try:
                    if isinstance(value, pd.Timestamp):
                        dt = value
                    elif isinstance(value, str):
                        # Farklı tarih formatlarını kontrol et
                        try:
                            # DD.MM.YYYY veya DD-MM-YYYY formatını kontrol et
                            if '.' in value:
                                dt = datetime.strptime(value, '%d.%m.%Y')
                            elif '-' in value and len(value.split('-')[0]) == 2:
                                dt = datetime.strptime(value, '%d-%m-%Y')
                            else:
                                dt = pd.to_datetime(value)
                        except:
                            dt = pd.to_datetime(value)
                    else:
                        dt = pd.to_datetime(value)
                    
                    # Tüm tarih alanları için aynı formatı kullan
                    return f"'{dt.strftime('%Y-%m-%d 00:00:00.000')}'"
                except Exception as e:
                    logging.error(f"Tarih dönüşüm hatası ({field}): {str(e)} - Değer: {value}")
                    return "NULL"
            
            return f"'{str(value)}'"
            
        except Exception as e:
            logging.error(f"Değer biçimlendirme hatası ({field}): {str(e)}")
            if field == 'PS':
                raise ValueError("PS (Personel No) boş olamaz!")
            if field == 'ESDRM':
                return "-1"
            if field == 'GSM':
                return "'(   )         '"
            if field == 'PKNO':
                return "'00000'"
            if field == 'MAAS':
                return "0"  # Maaş için varsayılan değer
            return "NULL"

    def generate_sql(self, schema):
        """SQL komutlarını oluştur"""
        sql_commands = []
        
        # Önce DELETE komutu ekle
        sql_commands.append("DELETE FROM KIMLIK;")
        
        # self.all_fields içinden sadece schema'da olan alanları filtrele
        valid_fields = [field for field in self.all_fields if field in schema]
        
        # NOT NULL kısıtlaması olan alanlar için özel kontrol
        not_null_fields = ['PS', 'ESDRM']  # NOT NULL kısıtlaması olan alanlar
        
        for i, row in enumerate(self.df.iterrows()):
            self._current_row_index = i  # Mevcut satır indeksini ayarla
            values = []
            
            # Tüm alanlar için değerleri hazırla
            for field in valid_fields:
                value = None
                
                # Excel sütun eşleştirmesini bul
                for excel_field, db_fields in self.column_mapping.items():
                    if field in db_fields:  # Bir Excel sütunu birden fazla DB alanına eşleşebilir
                        combo = self.filters.get(excel_field)
                        if combo and combo.currentText() != "Sütun Seçin":
                            excel_col = combo.currentText()
                            if excel_col in self.df.columns:
                                value = row[1][excel_col]  # row[1] DataFrame satırını içerir
                                break
                
                try:
                    # Değeri formatla
                    formatted_value = self.format_value(value, field, schema[field])
                    
                    # NOT NULL alanlar için özel kontrol
                    if field in not_null_fields and (formatted_value == 'NULL' or formatted_value is None):
                        if field == 'PS':
                            raise ValueError(f"PS (Personel No) alanı boş olamaz! Satır: {i+1}")
                        elif field == 'ESDRM':
                            formatted_value = "-1"  # ESDRM için varsayılan değer
                    
                    # ESDRM alanı için son bir kontrol - negatif değerleri düzelt
                    if field == 'ESDRM' and formatted_value.strip('-').isdigit():
                        val = int(formatted_value)
                        if val not in [0, 1, -1]:
                            formatted_value = "-1"
                    
                    # ADRES alanı için özel SQL işleme
                    if field == 'ADRES':
                        if formatted_value == 'NULL' or formatted_value == "''":
                            formatted_value = "''"
                        # ADRES boş değilse uzunluk kontrolü yap
                        elif len(formatted_value) > 77:  # 75 + 2 (tırnak işaretleri)
                            # Log oluştur ve uyarı ver
                            logging.warning(f"ADRES alanı 75 karakterden uzun: {formatted_value}")
                            # 75 karaktere kısalt
                            formatted_value = formatted_value[:76] + "'"
                    
                    values.append(formatted_value)
                except Exception as e:
                    logging.error(f"Alan {field} için değer biçimlendirme hatası: {str(e)}")
                    # Hata durumunda varsayılan değerler
                    if field in not_null_fields:
                        if field == 'PS':
                            raise ValueError(f"PS (Personel No) alanı hatalı! Satır: {i+1}")
                        elif field == 'ESDRM':
                            values.append("-1")
                    else:
                        if 'VARCHAR' in schema[field]:
                            values.append("''")
                        else:
                            values.append("NULL")
            
            try:
                # SQL komutunu oluştur
                fields_str = ','.join(valid_fields)
                values_str = ','.join(values)
                sql = f"INSERT INTO KIMLIK ({fields_str}) VALUES ({values_str});"
                # SQL komutunu kontrol et
                if len(values) != len(valid_fields):
                    logging.error(f"Alan ve değer sayısı eşleşmiyor. Satır: {i+1}")
                    continue
                
                sql_commands.append(sql)
            except Exception as e:
                logging.error(f"SQL oluşturma hatası. Satır: {i+1}. Hata: {str(e)}")
                continue
        
        return sql_commands

    
    def generate_maas_sql(self, schema):
        """MAAS tablosu için SQL oluştur"""
        pkno_combo = self.filters.get('Personel Kart No')
        maas_combo = self.filters.get('Maaş')
        
        if not pkno_combo or pkno_combo.currentText() == "Sütun Seçin":
            raise ValueError("Lütfen Personel Kart No sütununu seçin!")
        if not maas_combo or maas_combo.currentText() == "Sütun Seçin":
            raise ValueError("Lütfen Maaş sütununu seçin!")

        sql_commands = []
        for _, row in self.df.iterrows():
            pkno = row[pkno_combo.currentText()]
            maas = row[maas_combo.currentText()]
            
            if not pd.isna(pkno) and not pd.isna(maas):
                # PKNO formatı
                formatted_pkno = f"'{int(pkno):05d}'"
                
                # Maaş formatı
                try:
                    maas_value = parse_maas(maas)  # YENİ
                    if maas_value > 0:
                        sql = f"""
                        INSERT INTO MAAS (ID, PKNO, BASTAR, BITTAR, UCRET)
                        VALUES (
                            (SELECT COALESCE(MAX(ID), 0) + 1 FROM MAAS),
                            {formatted_pkno},
                            '1900-01-01 00:00:00.000',
                            '2099-12-31 00:00:00.000',
                            {maas_value}
                        );"""
                        sql_commands.append(sql)
                except Exception as e:
                    continue

        return sql_commands

    def format_phone_number(self, phone):
        """Telefon numaralarını standart formata dönüştür"""
        if pd.isna(phone):
            return None
        
        # Telefon numarasını temizle
        cleaned = str(phone).replace('(', '').replace(')', '').replace('-', '').replace(' ', '')
        
        # Başındaki +90 veya 0'ı kaldır
        if cleaned.startswith('+90'):
            cleaned = cleaned[3:]
        if cleaned.startswith('0'):
            cleaned = cleaned[1:]
        
        # Sadece rakamları al
        cleaned = ''.join(filter(str.isdigit, cleaned))
        
        # Uzunluk kontrolü
        if len(cleaned) != 10:
            return None
        
        return cleaned

    def validate_data(self, df, field, value, schema):
        """Veri doğrulama kontrolleri"""
        if field == 'PS' and pd.isna(value):
            raise ValueError(f"PS (Personel No) alanı boş olamaz!")
        
        if field == 'ESDRM':
            try:
                int_val = int(float(str(value))) if not pd.isna(value) else -1
                # 0, 1 ve -1 değerleri geçerli
                if int_val not in [0, 1, -1]:
                    raise ValueError(f"ESDRM (Evlilik Durumu) sadece 0, 1 veya -1 olabilir! {int_val} değeri geçersiz.")
            except ValueError as e:
                raise ValueError(f"ESDRM (Evlilik Durumu) sayısal değer olmalıdır!")
            
        if 'VARCHAR' in schema[field]:
            max_length = int(schema[field].split('(')[1].split(')')[0])
            if not pd.isna(value) and len(str(value)) > max_length:
                print(f"Uyarı: {field} alanı {len(str(value))} karakter. {max_length} karaktere kısaltılacak.") 