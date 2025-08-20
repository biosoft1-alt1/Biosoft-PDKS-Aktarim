import sys
import fdb
import json
import traceback
import pandas as pd
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QFont, QIcon, QPalette, QColor, QBrush
from PyQt5.QtWidgets import QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout
from PyQt5.QtWidgets import QLabel, QComboBox, QPushButton, QTableWidget, QTableWidgetItem
from PyQt5.QtWidgets import QFileDialog, QMessageBox, QFrame, QHeaderView, QScrollArea
from PyQt5.QtWidgets import QListWidget, QLineEdit, QListWidgetItem, QProgressDialog
from handlers import ReferenceTableHandler, KimlikTableHandler
from data_converter import DataConverter
from sql_builder import SQLBuilder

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
        value_str = value_str.replace('.', '').replace(',', '.')
    elif value_str.count(',') == 1:
        value_str = value_str.replace(',', '.')
    try:
        return float(value_str)
    except Exception:
        return 0.0

def exception_hook(exctype, value, tb):
    print('Exception hook triggered:')
    print('Type:', exctype)
    print('Value:', value)
    print('Traceback:', ''.join(traceback.format_tb(tb)))
    sys.__excepthook__(exctype, value, tb)
    sys.exit(1)

# Tablo şemaları
TABLE_SCHEMAS = {
    'KIMLIK': {
        'PS': 'INTEGER NOT NULL',
        'PKNO': 'VARCHAR(5)',
        'GRUP': 'INTEGER',
        'SERVIS': 'INTEGER',
        'SIRKET': 'INTEGER',
        'BOLUM': 'INTEGER',
        'DURUM': 'INTEGER',
        'GOREV': 'INTEGER',
        'IGTARIH': 'TIMESTAMP',
        'ICTARIH': 'TIMESTAMP',
        'MAAS': 'DOUBLE PRECISION',
        'NSUCRET': 'DOUBLE PRECISION',
        'MSUCRET': 'DOUBLE PRECISION',
        'EMAAS': 'DOUBLE PRECISION',
        'DYER': 'VARCHAR(20)',
        'DTARIH': 'TIMESTAMP',
        'IL': 'VARCHAR(20)',
        'ILCE': 'VARCHAR(20)',
        'CINSIYET': 'VARCHAR(1)',
        'CILTNO': 'VARCHAR(7)',
        'KSIRANO': 'VARCHAR(5)',
        'SAYFANO': 'VARCHAR(5)',
        'NCVTAR': 'TIMESTAMP',
        'NCVNED': 'VARCHAR(10)',
        'KAYITNO': 'VARCHAR(5)',
        'VYER': 'VARCHAR(20)',
        'BABAAD': 'VARCHAR(15)',
        'ANAAD': 'VARCHAR(15)',
        'MEDHAL': 'VARCHAR(7)',
        'ASDURUM': 'VARCHAR(7)',
        'KGB': 'VARCHAR(8)',
        'UYRUK': 'VARCHAR(7)',
        'ESINIF': 'VARCHAR(1)',
        'EVILILCE': 'VARCHAR(35)',
        'EBELGENO': 'VARCHAR(20)',
        'EVTAR': 'TIMESTAMP',
        'EKC': 'VARCHAR(10)',
        'AYNO': 'VARCHAR(2)',
        'ELBNO': 'VARCHAR(2)',
        'KULIZIN': 'INTEGER',
        'CCKSAY': 'INTEGER',
        'EGTDURUM': 'VARCHAR(10)',
        'YDIL': 'VARCHAR(10)',
        'EVTEL': 'VARCHAR(15)',
        'UALAN': 'VARCHAR(15)',
        'SSKNO': 'VARCHAR(30)',
        'UKNO': 'VARCHAR(11)',
        'BHNO': 'VARCHAR(30)',
        'VKNO': 'VARCHAR(10)',
        'ICIKSEBEB': 'VARCHAR(40)',
        'RESIM': 'BLOB SUB_TYPE 2',
        'GYUCRET': 'DOUBLE PRECISION',
        'GYEMUCRET': 'DOUBLE PRECISION',
        'GSM': 'VARCHAR(15)',
        'ADRES': 'VARCHAR(75)',
        'AD': 'VARCHAR(15)',
        'SOYAD': 'VARCHAR(20)',
        'SICILNO': 'VARCHAR(10)',
        'ESDRM': 'SMALLINT NOT NULL DEFAULT -1',
        'TERMPASS': 'VARCHAR(50)',
        'TERMCARDNO': 'VARCHAR(50)',
        'ILKGIRTAR': 'TIMESTAMP',
        'SGKTUR': 'VARCHAR(5)',
        'SUBE': 'INTEGER'
    },
    'BOLUM': {
        'KOD': 'INTEGER NOT NULL',
        'AD': 'VARCHAR(30) CHARACTER SET WIN1254'
    },
    'GOREV': {
        'KOD': 'INTEGER NOT NULL',
        'AD': 'VARCHAR(30) CHARACTER SET WIN1254'
    },
    'DURUM': {
        'KOD': 'INTEGER NOT NULL',
        'AD': 'VARCHAR(30) CHARACTER SET WIN1254'
    },
    'FIRMA': {
        'KOD': 'INTEGER NOT NULL',
        'AD': 'VARCHAR(50) CHARACTER SET WIN1254',
        'ADRES': 'VARCHAR(45) CHARACTER SET WIN1254',
        'TEL1': 'VARCHAR(16)',
        'TEL2': 'VARCHAR(16)',
        'FAX': 'VARCHAR(16)',
        'IL': 'VARCHAR(20) CHARACTER SET WIN1254',
        'ILCE': 'VARCHAR(20) CHARACTER SET WIN1254',
        'SSK': 'VARCHAR(30)',
        'AKTIF': 'VARCHAR(1)',
        'KODSTR': 'VARCHAR(20)'
    },
    'MAAS': {
        'ID': 'INTEGER NOT NULL',
        'PKNO': 'VARCHAR(5)',
        'BASTAR': 'TIMESTAMP',
        'BITTAR': 'TIMESTAMP',
        'UCRET': 'DOUBLE PRECISION'
    },
    'SUBE': {
        'ID': 'INTEGER NOT NULL',
        'KOD': 'VARCHAR(20)',
        'AD': 'VARCHAR(100) CHARACTER SET WIN1254'
    },
    'SERVIS': {
        'KOD': 'INTEGER NOT NULL',
        'AD': 'VARCHAR(30) CHARACTER SET WIN1254'
    }
}

MAAS_DEFAULTS = {
    'BITTAR': "'2099-12-31 00:00:00.000'",
    'BASTAR': "'1900-01-01 00:00:00.000'"
}

class PersonelAktarim(QMainWindow):
    def __init__(self):
        super().__init__()  # QMainWindow'un __init__ metodunu çağır
        try:
            self.df = None
            self.con = None
            self.cur = None
            self.db_path = None
            self.generated_sql = None
            self.filters = {}
            
            # Excel sütun adları ile veritabanı alan adları eşleştirmesi
            self.column_mapping = {
                'PS NO': ['PS'],
                'Personel Kart No': ['PKNO'],
                'TC Kimlik No': ['UKNO'],
                'Adı': ['AD'],
                'Soyadı': ['SOYAD'],
                'Grubu': ['GRUP'],
                'Bölümü': ['BOLUM'],
                'Durumu': ['DURUM'],
                'Servisi': ['SERVIS'],
                'Şirketi': ['SIRKET'],
                'Görevi': ['GOREV'],
                'İşe Giriş Tarihi': ['IGTARIH', 'ILKGIRTAR'],
                'İşten Çıkış Tarihi': ['ICTARIH'],
                'Maaş': ['MAAS'],
                'Normal Saat Ücreti': ['NSUCRET'],
                'Mesai Saat Ücreti': ['MSUCRET'],
                'Ek Maaş': ['EMAAS'],
                'Doğum Yeri': ['DYER'],
                'Doğum Tarihi': ['DTARIH'],
                'İl': ['IL'],
                'İlçe': ['ILCE'],
                'Cinsiyet': ['CINSIYET'],
                'Cilt No': ['CILTNO'],
                'Kütük Sıra No': ['KSIRANO'],
                'Sayfa No': ['SAYFANO'],
                'Nüfus Cüzdan Tarihi': ['NCVTAR'],
                'Nüfus Cüzdan Nedeni': ['NCVNED'],
                'Kayıt No': ['KAYITNO'],
                'Verildiği Yer': ['VYER'],
                'Baba Adı': ['BABAAD'],
                'Ana Adı': ['ANAAD'],
                'Medeni Hali': ['MEDHAL'],
                'Askerlik Durumu': ['ASDURUM'],
                'Kan Grubu': ['KGB'],
                'Uyruk': ['UYRUK'],
                'Ehliyet Sınıfı': ['ESINIF'],
                'Evlenme İlçesi': ['EVILILCE'],
                'Evlenme Belge No': ['EBELGENO'],
                'Evlenme Tarihi': ['EVTAR'],
                'Ek Çocuk': ['EKC'],
                'Ayakkabı No': ['AYNO'],
                'Elbise No': ['ELBNO'],
                'Kullanılan İzin': ['KULIZIN'],
                'Çocuk Sayısı': ['CCKSAY'],
                'Eğitim Durumu': ['EGTDURUM'],
                'Yabancı Dil': ['YDIL'],
                'Ev Telefonu': ['EVTEL'],
                'Uzmanlık Alanı': ['UALAN'],
                'SGK No': ['SSKNO'],
                'Banka Hesap No': ['BHNO'],
                'Vergi Kimlik No': ['VKNO'],
                'İşten Çıkış Sebebi': ['ICIKSEBEB'],
                'Günlük Yemek Ücreti': ['GYUCRET'],
                'Günlük Yemek Ek Ücreti': ['GYEMUCRET'],
                'GSM': ['GSM'],
                'Adres': ['ADRES'],
                'Sicil No': ['SICILNO'],
                'Evlilik Durumu': ['ESDRM'],
                'Terminal Şifresi': ['TERMPASS'],
                'Terminal Kart No': ['TERMCARDNO'],
                'SGK Türü': ['SGKTUR'],
                'Şube': ['SUBE']
            }
            
            # Tablo şeması
            self.kimlik_schema = {
                'PS': 'INTEGER', 'PKNO': 'VARCHAR(5)',
                'UKNO': 'VARCHAR(11)', 'AD': 'VARCHAR(50)',
                'GRUP': 'INTEGER', 'BOLUM': 'INTEGER',
                'GOREV': 'INTEGER', 'FIRMA': 'INTEGER',
                'SUBE': 'INTEGER', 'SERVIS': 'INTEGER',
                'DURUM': 'INTEGER', 'IGTARIH': 'TIMESTAMP',
                'ILKGIRTAR': 'TIMESTAMP', 'DYER': 'VARCHAR(30)',
                'DTARIH': 'TIMESTAMP', 'GSM': 'VARCHAR(15)',
                'ADRES': 'VARCHAR(75)', 'MAAS': 'DOUBLE PRECISION'  # Maaş alanı tipi
            }
            
            self.tables = [
                'KIMLIK', 'BOLUM', 'GOREV', 'FIRMA',
                'MAAS', 'SERVIS', 'SUBE', 'DURUM'
            ]
            
            self.initUI()
            self.apply_styles()
            
            self.table.itemSelectionChanged.connect(self.on_excel_selection_changed)
            
        except Exception as e:
            print(f"Başlatma hatası: {str(e)}")
            traceback.print_exc()
            QMessageBox.critical(None, "Kritik Hata", f"Uygulama başlatılamadı:\n{str(e)}")
            sys.exit(1)

    def connectDB(self):
        try:
            if not self.db_path:
                QMessageBox.warning(self, "Uyarı", "Lütfen önce veritabanı dosyasını seçin!")
                return False

            if self.con:  # Eğer mevcut bağlantı varsa kapat
                try:
                    self.cur.close()
                    self.con.close()
                except:
                    pass

            self.con = fdb.connect(
                host='localhost',
                database=self.db_path,
                user='SYSDBA',
                password='masterkey',
                charset='WIN1254'
            )
            self.cur = self.con.cursor()
            print("Veritabanı bağlantısı başarılı!")
            QMessageBox.information(self, "Başarılı", "Veritabanı bağlantısı başarılı!")
            return True
        except Exception as e:
            self.con = None
            self.cur = None
            QMessageBox.critical(self, "Bağlantı Hatası", 
                f"Veritabanına bağlanılamadı:\n{str(e)}\n\n"
                f"Lütfen şunları kontrol edin:\n"
                f"1. Veritabanı dosyası mevcut mu?\n"
                f"2. Dosya yolu doğru mu?\n"
                f"3. Firebird servisi çalışıyor mu?\n"
                f"4. Kullanıcı yetkileri yeterli mi?")
            return False

    def select_database(self):
        try:
            file_name, _ = QFileDialog.getOpenFileName(
                self,
                "Veritabanı Dosyası Seç",
                "",
                "Firebird Database Files (*.GDB *.FDB)"
            )
            
            if file_name:
                self.db_path = file_name
                self.connectDB()  # Yeni veritabanına bağlan
                
        except Exception as e:
            print(f"Veritabanı seçme hatası: {str(e)}")
            traceback.print_exc()
            QMessageBox.critical(self, "Hata", f"Veritabanı seçilirken hata oluştu:\n{str(e)}")

    def apply_styles(self):
        # Ana stil tanımlamaları
        self.setStyleSheet("""
            QMainWindow {
                background-color: #f5f5f5;
            }
            QLabel {
                color: #202020;
                font-size: 12px;
                font-weight: bold;
                padding: 5px;
            }
            QComboBox {
                border: 1px solid #e0e0e0;
                border-radius: 4px;
                padding: 6px;
                background-color: white;
                min-width: 120px;
                margin: 2px;
            }
            QComboBox:hover {
                border: 1px solid #0078d4;
                background-color: #f8f8f8;
            }
            QComboBox:focus {
                border: 2px solid #0078d4;
            }
            QPushButton {
                background-color: #0078d4;
                color: white;
                border: none;
                padding: 6px 8px;
                border-radius: 4px;
                font-weight: bold;
                margin: 2px 0;
            }
            QPushButton:hover {
                background-color: #106ebe;
            }
            QPushButton:pressed {
                background-color: #005a9e;
            }
            QTableWidget {
                background-color: white;
                gridline-color: #e0e0e0;
                border: 1px solid #e0e0e0;
                border-radius: 8px;
            }
            QTableWidget::item {
                padding: 4px 8px;
                border-bottom: 1px solid #f0f0f0;
                color: #000000;
            }
            QHeaderView::section {
                background-color: #f8f9fa;
                color: #202020;
                padding: 8px;
                border: none;
                border-bottom: 1px solid #e0e0e0;
                font-weight: bold;
                font-size: 13px;
                text-align: left;
            }
            QTableWidget::item:selected {
                background-color: #e5f3ff;
                color: #000000;
            }
            QTableWidget::item:alternate {
                background-color: #f9f9f9;
            }
            #left_panel, #right_panel {
                background-color: rgba(255, 255, 255, 0.95);
                border-radius: 8px;
                margin: 8px;
                padding: 12px;
                border: 1px solid #e0e0e0;
            }
            #excel_btn {
                background-color: #13a10e;
            }
            #excel_btn:hover {
                background-color: #0e780a;
            }
            #reset_btn {
                background-color: #d13438;
            }
            #reset_btn:hover {
                background-color: #a4262c;
            }
            #template_btn {
                background-color: #107c41;
            }
            #template_btn:hover {
                background-color: #0a5a2d;
            }
            QScrollArea {
                border: none;
                background-color: transparent;
            }
            QScrollBar:vertical {
                border: none;
                background-color: #f0f0f0;
                width: 14px;
                margin: 0px;
            }
            QScrollBar::handle:vertical {
                background-color: #c0c0c0;
                min-height: 30px;
                border-radius: 7px;
                margin: 2px;
            }
            QScrollBar::handle:vertical:hover {
                background-color: #a0a0a0;
            }
            QScrollBar::add-line:vertical {
                height: 0px;
            }
            QScrollBar::sub-line:vertical {
                height: 0px;
            }
            QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical {
                background: none;
                height: 0px;
            }
        """)

    def initUI(self):
        self.setWindowTitle('Personel Veri Aktarım Sistemi')
        self.setGeometry(100, 100, 800, 600)  # Pencere boyutu küçültüldü
        self.setMinimumSize(800, 600)  # Minimum boyut da küçültüldü
        # self.showMaximized()  # Maximize kaldırıldı

        # Ana widget ve layout
        main_widget = QWidget()
        self.setCentralWidget(main_widget)
        layout = QHBoxLayout()
        layout.setSpacing(20)
        main_widget.setLayout(layout)

        # Sol panel
        left_panel = QFrame()
        left_panel.setObjectName("left_panel")
        left_layout = QVBoxLayout()
        left_panel.setLayout(left_layout)
        left_panel.setFixedWidth(350)  # Sol panel genişliği

        # Başlık
        title_label = QLabel("Veri Aktarım Paneli")
        title_label.setStyleSheet("font-size: 16px; color: #2c3e50; padding: 10px;")
        left_layout.addWidget(title_label)

        # Ayırıcı çizgi
        line = QFrame()
        line.setFrameShape(QFrame.HLine)
        line.setStyleSheet("background-color: #bdc3c7;")
        left_layout.addWidget(line)

        # Filtre alanları
        self.filters = {}
        filter_fields = {
            'Temel Bilgiler': [
                'PS NO', 'Personel Kart No', 'Sicil No',
                'TC Kimlik No', 'Adı', 'Soyadı',
            ],
            'İş Bilgileri': [
                'Grubu', 'Bölümü', 'Görevi', 'Şirketi',
                'Şube', 'Servisi', 'Durumu', 'İşe Giriş Tarihi',
                'İşten Çıkış Tarihi', 'İşten Çıkış Sebebi', 'İlk Giriş Tarihi',
            ],
            'Ücret Bilgileri': [
                'Maaş', 'Normal Saat Ücreti', 'Mesai Saat Ücreti',
                'Ek Maaş', 'Günlük Yemek Ücreti', 'Günlük Yemek Ek Ücreti',
            ],
            'Kişisel Bilgiler': [
                'Doğum Yeri', 'Doğum Tarihi', 'İl',
                'İlçe', 'Cinsiyet', 'Medeni Hali',
                'Evlilik Durumu', 'Evlenme İlçesi', 'Evlenme Belge No',
                'Evlenme Tarihi', 'Baba Adı', 'Ana Adı',
                'Çocuk Sayısı', 'Ek Çocuk',
            ],
            'İletişim Bilgileri': [
                'GSM', 'Ev Telefonu', 'Adres',
            ],
            'Resmi Bilgiler': [
                'Cilt No', 'Kütük Sıra No',
                'Sayfa No', 'Nüfus Cüzdan Tarihi', 'Nüfus Cüzdan Nedeni',
                'Kayıt No', 'Verildiği Yer', 'SGK No',
                'SGK Türü', 'Vergi Kimlik No', 'Banka Hesap No',
            ],
            'Diğer Bilgiler': [
                'Askerlik Durumu', 'Kan Grubu', 'Uyruk',
                'Ehliyet Sınıfı', 'Ayakkabı No', 'Elbise No',
                'Kullanılan İzin', 'Eğitim Durumu', 'Yabancı Dil',
                'Uzmanlık Alanı', 'Terminal Şifresi', 'Terminal Kart No',
            ],
        }
        
        filters_widget = QWidget()
        filters_layout = QVBoxLayout()
        filters_layout.setSpacing(1)  # Alanlar arası boşluğu azalt
        filters_widget.setLayout(filters_layout)
        
        # Scroll için QScrollArea ekle
        scroll = QScrollArea()
        scroll.setWidget(filters_widget)
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        
        # Her kategori için başlık ve alanları ekle
        for category_name, fields in filter_fields.items():
            # Kategori başlığı
            category_label = QLabel(category_name)
            category_label.setStyleSheet("""
                color: #0078d4;
                font-weight: bold;
                font-size: 14px;
                padding: 10px 2px 5px 2px;
                border-bottom: 1px solid #e0e0e0;
            """)
            filters_layout.addWidget(category_label)
            
            # Kategori altındaki alanlar
            for field in fields:
                filter_layout = QHBoxLayout()
                filter_layout.setSpacing(2)
                
                label = QLabel(field)
                label.setStyleSheet("""
                    color: #202020;
                    font-weight: normal;
                    padding: 1px 2px;
                    min-width: 120px;
                    max-width: 120px;
                """)
                
                combo = QComboBox()
                combo.addItem("Sütun Seçin")
                combo.setEnabled(False)
                combo.setStyleSheet("""
                    QComboBox {
                        border: 1px solid #e0e0e0;
                        border-radius: 4px;
                        padding: 4px 8px 4px 8px;
                        background-color: white;
                        min-width: 200px;
                        max-width: 200px;
                    }
                    QComboBox::drop-down {
                        border: none;
                        width: 20px;
                    }
                    QComboBox::down-arrow {
                        image: url(down_arrow.png);
                        width: 12px;
                        height: 12px;
                    }
                    QComboBox QAbstractItemView {
                        border: 1px solid #e0e0e0;
                        selection-background-color: #e5f3ff;
                        selection-color: black;
                        background-color: white;
                        padding: 4px;
                    }
                """)
                
                # ComboBox değişikliğinde çalışacak fonksiyonu bağla
                combo.currentTextChanged.connect(lambda text, f=field: self.on_filter_changed(f))
                
                self.filters[field] = combo
                
                filter_layout.addWidget(label)
                filter_layout.addWidget(combo)
                filter_layout.setContentsMargins(1, 1, 15, 1)
                filters_layout.addLayout(filter_layout)
        
        filters_layout.setContentsMargins(2, 2, 2, 2)  # Widget kenar boşluklarını azalt
        left_layout.addWidget(scroll)

        # Butonlar
        btn_layout = QVBoxLayout()
        
        # Excel şablonu oluşturma butonu
        self.create_template_btn = QPushButton('Excel Şablonu Oluştur')
        self.create_template_btn.setObjectName("template_btn")
        self.create_template_btn.clicked.connect(self.create_excel_template)
        
        # Veritabanı seçme butonu
        self.db_btn = QPushButton('Veritabanı Seç')
        self.db_btn.setObjectName("db_btn")
        self.db_btn.clicked.connect(self.select_database)
        
        self.excel_btn = QPushButton('Excel Dosyası Seç')
        self.excel_btn.setObjectName("excel_btn")
        self.excel_btn.clicked.connect(self.load_excel)
        
        self.reset_btn = QPushButton('Sıfırla')
        self.reset_btn.setObjectName("reset_btn")
        self.reset_btn.clicked.connect(self.reset_table)
        
        self.sql_insert_btn = QPushButton('Veritabanına Aktar')
        self.sql_insert_btn.clicked.connect(self.insert_to_database)
        self.sql_insert_btn.setEnabled(False)
        
        # Eşleştirme kaydetme/yükleme butonları
        self.save_mappings_btn = QPushButton('Eşleştirmeleri Kaydet')
        self.save_mappings_btn.clicked.connect(self.save_mappings)
        self.save_mappings_btn.setEnabled(False)
        
        self.load_mappings_btn = QPushButton('Eşleştirmeleri Yükle')
        self.load_mappings_btn.clicked.connect(self.load_mappings)
        self.load_mappings_btn.setEnabled(False)
        
        btn_layout.addWidget(self.create_template_btn)
        btn_layout.addWidget(self.db_btn)
        btn_layout.addWidget(self.excel_btn)
        btn_layout.addWidget(self.reset_btn)
        btn_layout.addWidget(self.sql_insert_btn)
        btn_layout.addWidget(self.save_mappings_btn)
        btn_layout.addWidget(self.load_mappings_btn)
        left_layout.addLayout(btn_layout)

        # Orta panel (Tablo)
        table_container = QFrame()
        table_container.setObjectName("table_container")
        table_layout = QVBoxLayout()
        table_container.setLayout(table_layout)
        
        table_title = QLabel("Veri Önizleme")
        table_title.setStyleSheet("font-size: 16px; color: #202020; padding: 10px; font-weight: bold;")
        table_layout.addWidget(table_title)
        
        self.table = QTableWidget()
        self.table.setColumnCount(6)
        headers = ['PS', 'PKNO', 'SERVIS', 'SIRKET', 'BOLUM', 'DURUM']
        self.table.setHorizontalHeaderLabels(headers)
        
        # Tablo başlık ve sütun ayarları
        header = self.table.horizontalHeader()
        header.setStretchLastSection(True)
        header.setSectionResizeMode(QHeaderView.Interactive)
        header.setDefaultAlignment(Qt.AlignLeft)  # Başlıkları sola hizala
        
        # Tablo stil ayarları
        self.table.setStyleSheet("""
            QTableWidget {
                background-color: white;
                gridline-color: #e0e0e0;
                border: 1px solid #e0e0e0;
                border-radius: 8px;
            }
            QTableWidget::item {
                padding: 4px 8px;
                border-bottom: 1px solid #f0f0f0;
                color: #000000;
            }
            QHeaderView::section {
                background-color: #f8f9fa;
                color: #202020;
                padding: 8px;
                border: none;
                border-bottom: 1px solid #e0e0e0;
                font-weight: bold;
                font-size: 13px;
                text-align: left;
            }
            QTableWidget::item:selected {
                background-color: #e5f3ff;
                color: #000000;
            }
            QTableWidget::item:alternate {
                background-color: #f9f9f9;
            }
        """)
        
        # Alternatif satır renkleri
        self.table.setAlternatingRowColors(True)
        
        # Minimum sütun genişliği
        for i in range(self.table.columnCount()):
            self.table.setColumnWidth(i, 150)
        
        table_layout.addWidget(self.table)

        # Sağ panel düzenlemeleri
        right_panel = QFrame()
        right_panel.setObjectName("right_panel")
        right_layout = QVBoxLayout()
        right_panel.setLayout(right_layout)
        right_panel.setFixedWidth(180)  # Genişlik artırıldı

        # Tablo başlığı
        tables_title = QLabel("Veritabanı\nTabloları")
        tables_title.setStyleSheet("""
            font-size: 14px; 
            color: #202020; 
            padding: 5px; 
            font-weight: bold;
            qproperty-alignment: AlignCenter;
        """)
        right_layout.addWidget(tables_title)

        # Tablo butonları için renkler
        table_colors = {
            'KIMLIK': {'normal': '#0078d4', 'hover': '#005a9e'},
            'MAAS': {'normal': '#00b294', 'hover': '#008975'},
            'BOLUM': {'normal': '#8649c7', 'hover': '#6a3a9f'},
            'GOREV': {'normal': '#847545', 'hover': '#665a35'},
            'FIRMA': {'normal': '#0099bc', 'hover': '#007591'},
            'SUBE': {'normal': '#4c4a48', 'hover': '#363432'},
            'SERVIS': {'normal': '#881798', 'hover': '#660f73'},
            'DURUM': {'normal': '#ca5010', 'hover': '#9e3f0c'}
        }

        # Tablo listesi
        tables = [
            # En sık kullanılan tablolar
            'KIMLIK', 'BOLUM', 'GOREV', 'FIRMA',
            # Diğer tablolar
            'MAAS', 'SERVIS', 'SUBE', 'DURUM'
        ]
        
        # Scroll için QScrollArea ekle
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)  # Yatay kaydırmayı kapat
        
        # Butonlar için container widget
        buttons_widget = QWidget()
        buttons_layout = QVBoxLayout()
        buttons_widget.setLayout(buttons_layout)
        
        for table in self.tables:  # self.tables listesini kullan
            btn = QPushButton(table)
            btn.setFixedHeight(28)
            colors = table_colors.get(table, {'normal': '#0078d4', 'hover': '#005a9e'})
            btn.setStyleSheet(f"""
                QPushButton {{
                    background-color: {colors['normal']};
                    color: white;
                    border: none;
                    padding: 4px;
                    border-radius: 4px;
                    font-weight: bold;
                    font-size: 11px;
                    margin: 1px;
                }}
                QPushButton:hover {{
                    background-color: {colors['hover']};
                }}
            """)
            btn.clicked.connect(lambda checked, t=table: self.on_table_button_clicked(t))
            buttons_layout.addWidget(btn)
        
        buttons_layout.setSpacing(2)  # Butonlar arası boşluk
        buttons_layout.setContentsMargins(2, 2, 2, 2)  # Kenar boşlukları
        
        scroll.setWidget(buttons_widget)
        right_layout.addWidget(scroll)

        # Layout'ları ana layout'a ekle
        layout.addWidget(left_panel)
        layout.addWidget(table_container)
        layout.addWidget(right_panel)

    def validate_empty_columns(self, df):
        """Boş sütunları kontrol et"""
        empty_cols = df.columns[df.isna().all()].tolist()
        return empty_cols

    def validate_numeric_fields(self, df, field, col):
        """Sayısal alan kontrolü"""
        if field in ['PS NO', 'Personel Kart No', 'Sicil No']:
            non_numeric = df[col].dropna().apply(lambda x: not str(x).isdigit()).any()
            if non_numeric:
                return f"{field} sütununda sayısal olmayan değerler var"
        return None

    def validate_date_fields(self, df, field, col):
        """Tarih alanı kontrolü"""
        if field in ['Doğum Tarihi', 'İşe Giriş Tarihi', 'İşten Çıkış Tarihi']:
            try:
                pd.to_datetime(df[col].dropna())
            except:
                return f"{field} sütununda geçersiz tarih formatı var"
        return None

    def validate_tc_no(self, df, field, col):
        """TC Kimlik No kontrolü"""
        if field == 'TC Kimlik No':
            invalid_tc = df[col].dropna().apply(lambda x: not (str(x).isdigit() and len(str(x)) == 11)).any()
            if invalid_tc:
                return f"{field} sütununda geçersiz TC Kimlik No var"
        return None

    def validate_phone(self, df, field, col):
        """Telefon numarası kontrolü"""
        if field == 'GSM':
            invalid_phone = df[col].dropna().apply(lambda x: not str(x).replace(' ', '').isdigit()).any()
            if invalid_phone:
                return f"{field} sütununda geçersiz telefon numarası var"
        return None

    def validate_field_length(self, df, field_name, col, db_field, max_length):
        """Alan uzunluğu kontrolü"""
        too_long = df[col].dropna().apply(lambda x: len(str(x)) > max_length).any()
        if too_long:
            return f"{field_name} sütununda {max_length} karakterden uzun değerler var"
        return None

    def validate_data(self, df):
        """Excel verilerini doğrula"""
        errors = []
        warnings = []
        
        # Boş sütun kontrolü
        empty_cols = self.validate_empty_columns(df)
        if empty_cols:
            warnings.append(f"Tamamen boş sütunlar: {', '.join(empty_cols)}")
        
        # Alan kontrolleri
        for field, combo in self.filters.items():
            if combo.currentText() != "Sütun Seçin":
                col = combo.currentText()
                
                # Sayısal alan kontrolü
                error = self.validate_numeric_fields(df, field, col)
                if error:
                    errors.append(error)
                
                # Tarih kontrolü
                error = self.validate_date_fields(df, field, col)
                if error:
                    errors.append(error)
                
                # TC No kontrolü
                error = self.validate_tc_no(df, field, col)
                if error:
                    errors.append(error)
                
                # Telefon kontrolü
                error = self.validate_phone(df, field, col)
                if error:
                    errors.append(error)
        
        # Karakter uzunluğu kontrolleri
        for table, schema in TABLE_SCHEMAS.items():
            for field, data_type in schema.items():
                if 'VARCHAR' in data_type:
                    max_length = int(data_type.split('(')[1].split(')')[0])
                    for field_name, combo in self.filters.items():
                        if combo.currentText() != "Sütun Seçin":
                            col = combo.currentText()
                            if self.column_mapping.get(field_name) == field:
                                warning = self.validate_field_length(df, field_name, col, field, max_length)
                                if warning:
                                    warnings.append(warning)
        
        return errors, warnings

    def prepare_dataframe(self, df):
        """DataFrame'i hazırla"""
        # Boş satır ve sütunları temizle
        df = df.dropna(how='all')  # Tamamen boş satırları sil
        df = df.dropna(axis=1, how='all')  # Tamamen boş sütunları sil
        return df

    def setup_table_widget(self, df):
        """Tablo widget'ını hazırla"""
        # Tablo boyutlarını ayarla
        self.table.setRowCount(len(df))
        self.table.setColumnCount(len(df.columns))
        
        # Sütun başlıklarını ayarla
        headers = list(df.columns)
        self.table.setHorizontalHeaderLabels(headers)
        
        # Her sütun için başlık öğesi oluştur
        for j in range(len(headers)):
            header_item = QTableWidgetItem(headers[j])
            header_item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            self.table.setHorizontalHeaderItem(j, header_item)
        
        # Tablo seçim davranışını ayarla
        self.table.setSelectionBehavior(QTableWidget.SelectColumns)
        self.table.setSelectionMode(QTableWidget.SingleSelection)
        
        # Alternatif satır renkleri
        self.table.setAlternatingRowColors(True)

    def fill_table_data(self, df, progress_dialog):
        """Tablo verilerini doldur"""
        headers = list(df.columns)
        total_rows = len(df)
        
        for i in range(total_rows):
            if progress_dialog.wasCanceled():
                return False
            
            for j in range(len(headers)):
                value = df.iloc[i, j]
                item = QTableWidgetItem()
                
                if pd.isna(value):
                    item.setText("")
                else:
                    if isinstance(value, pd.Timestamp):
                        item.setText(value.strftime('%Y-%m-%d'))
                    elif pd.api.types.is_numeric_dtype(df[headers[j]]):
                        if isinstance(value, (int, float)):
                            item.setText(str(int(value)))
                        else:
                            item.setText(str(value))
                    else:
                        item.setText(str(value))
                
                self.table.setItem(i, j, item)
            
            # İlerleme çubuğunu güncelle
            progress_dialog.setValue(50 + int((i + 1) / total_rows * 40))
        
        return True

    def update_column_filters(self, df):
        """Sütun filtrelerini güncelle"""
        excel_headers = list(df.columns)
        for field, combo in self.filters.items():
            combo.clear()
            combo.addItem("Sütun Seçin")
            combo.addItems(excel_headers)
            combo.setEnabled(True)

    def adjust_column_widths(self):
        """Sütun genişliklerini ayarla"""
        self.table.resizeColumnsToContents()
        
        # Minimum ve maksimum sütun genişliklerini ayarla
        for i in range(self.table.columnCount()):
            width = self.table.columnWidth(i)
            if width < 100:  # Minimum genişlik
                self.table.setColumnWidth(i, 100)
            elif width > 300:  # Maksimum genişlik
                self.table.setColumnWidth(i, 300)

    def load_excel(self):
        try:
            file_name, _ = QFileDialog.getOpenFileName(
                self,
                "Excel Dosyası Seç",
                "",
                "Excel Files (*.xlsx *.xls)"
            )
            
            if not file_name:
                return
                
            print(f"Excel dosyası yükleniyor: {file_name}")
            
            # İlerleme dialog'u
            progress = QProgressDialog("Excel dosyası yükleniyor...", "İptal", 0, 100, self)
            progress.setWindowModality(Qt.WindowModal)
            progress.setAutoClose(True)
            progress.setValue(0)
            
            # Excel dosyasını yükle
            self.df = pd.read_excel(file_name)
            progress.setValue(20)
            
            # DataFrame'i hazırla
            self.df = self.prepare_dataframe(self.df)
            progress.setValue(30)
            
            # Veri doğrulama
            errors, warnings = self.validate_data(self.df)
            
            if errors:
                error_msg = "Veri doğrulama hataları:\n\n" + "\n".join(errors)
                QMessageBox.critical(self, "Veri Doğrulama Hatası", error_msg)
                return
            
            if warnings:
                warning_msg = "Veri doğrulama uyarıları:\n\n" + "\n".join(warnings)
                reply = QMessageBox.warning(self, "Veri Doğrulama Uyarısı", 
                    warning_msg + "\n\nDevam etmek istiyor musunuz?",
                    QMessageBox.Yes | QMessageBox.No)
                if reply == QMessageBox.No:
                    return
            
            progress.setValue(40)
            
            # Tablo widget'ını hazırla
            self.setup_table_widget(self.df)
            progress.setValue(50)
            
            # Tablo verilerini doldur
            if not self.fill_table_data(self.df, progress):
                return
            
            # Sütun filtrelerini güncelle
            self.update_column_filters(self.df)
            
            # Sütun genişliklerini ayarla
            self.adjust_column_widths()

            progress.setValue(100)
            print("Excel dosyası başarıyla yüklendi")
            print(f"Yüklenen veri boyutu: {len(self.df)} satır, {len(self.df.columns)} sütun")
            print("Sütunlar:", list(self.df.columns))

            # Excel yüklendiğinde eşleştirme butonlarını aktif et
            self.save_mappings_btn.setEnabled(True)
            self.load_mappings_btn.setEnabled(True)

        except Exception as e:
            print(f"Hata oluştu: {str(e)}")
            print("Hata detayı:")
            traceback.print_exc()
            QMessageBox.critical(self, "Hata", f"Excel dosyası yüklenirken hata oluştu:\n{str(e)}")

    def reset_table(self):
        self.table.setRowCount(0)
        for combo in self.filters.values():
            combo.clear()
            combo.addItem("Sütun Seçin")
            combo.setEnabled(False)

    def generate_sql(self):
        try:
            if self.df is None:
                QMessageBox.warning(self, "Uyarı", "Önce Excel dosyası yükleyin!")
                return

            # Seçili alan eşleştirmelerini topla
            selected_mappings = {}
            for field, combo in self.filters.items():
                if combo.currentText() != "Sütun Seçin":
                    selected_mappings[combo.currentText()] = self.column_mapping[field]

            if not selected_mappings:
                QMessageBox.warning(self, "Uyarı", "Lütfen en az bir alan eşleştirmesi yapın!")
                return

            # SQL sorgularını oluştur
            sql_queries = []
            table_name = "KIMLIK"  # Hedef tablo adı
            
            for index, row in self.df.iterrows():
                columns = []
                values = []
                
                for excel_column, db_columns in selected_mappings.items():
                    if excel_column in self.df.columns:
                        value = row[excel_column]
                        
                        # Sadece dolu alanları ekle
                        if not pd.isna(value) and str(value).strip() != '':
                            for db_column in db_columns:
                                columns.append(db_column)
                                
                                # Veri tipine göre format
                                if isinstance(value, pd.Timestamp):
                                    formatted_value = f"'{value.strftime('%Y-%m-%d')}'"
                                elif isinstance(value, (int, float)):
                                    formatted_value = str(int(value))  # Tam sayıya çevir
                                else:
                                    # Özel karakterleri temizle
                                    value = str(value).replace("'", "''")
                                    formatted_value = f"'{value}'"
                                
                                values.append(formatted_value)
                
                if columns and values:
                    sql = f"INSERT INTO {table_name} ({', '.join(columns)}) VALUES ({', '.join(values)});"
                    sql_queries.append(sql)

            if not sql_queries:
                QMessageBox.warning(self, "Uyarı", "Oluşturulacak SQL sorgusu bulunamadı!")
                return

            self.generated_sql = "\n".join(sql_queries)
            
            # SQL önizleme göster
            preview = self.generated_sql[:1000] + "..." if len(self.generated_sql) > 1000 else self.generated_sql
            QMessageBox.information(self, "SQL Oluşturuldu", 
                f"Toplam {len(sql_queries)} sorgu oluşturuldu.\n\nÖnizleme:\n{preview}")
            
            # SQL Kaydet ve Veritabanına Aktar butonlarını aktif et
            self.sql_insert_btn.setEnabled(True)

        except Exception as e:
            print(f"SQL oluşturma hatası: {str(e)}")
            traceback.print_exc()
            QMessageBox.critical(self, "Hata", f"SQL oluşturulurken hata oluştu:\n{str(e)}")

    def save_sql(self):
        try:
            if not self.generated_sql:
                QMessageBox.warning(self, "Uyarı", "Önce SQL oluşturun!")
                return

            file_name, _ = QFileDialog.getSaveFileName(
                self,
                "SQL Dosyasını Kaydet",
                "",
                "SQL Files (*.sql)"
            )
            
            if file_name:
                with open(file_name, 'w', encoding='utf-8') as f:
                    f.write(self.generated_sql)
                QMessageBox.information(self, "Başarılı", "SQL dosyası kaydedildi!")

        except Exception as e:
            print(f"SQL kaydetme hatası: {str(e)}")
            traceback.print_exc()
            QMessageBox.critical(self, "Hata", f"SQL kaydedilirken hata oluştu:\n{str(e)}")

    def insert_to_database(self):
        """SQL komutlarını veritabanında çalıştır"""
        try:
            if not self.generated_sql:
                QMessageBox.warning(self, "Uyarı", "Önce SQL oluşturun!")
                return

            # Veritabanı bağlantısını kontrol et
            if not self.con or not self.cur:
                if not self.connectDB():
                    return

            reply = QMessageBox.question(self, 'Onay', 
                'Veriler veritabanına aktarılacak. Bu işlem geri alınamaz.\nDevam etmek istiyor musunuz?',
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)

            if reply == QMessageBox.Yes:
                # SQL komutlarını ayır ve sırala (önce DELETE sonra INSERT)
                sql_commands = []
                delete_commands = []
                insert_commands = []
                
                for cmd in self.generated_sql.split(';'):
                    cmd = cmd.strip()
                    if cmd:
                        if cmd.upper().startswith('DELETE'):
                            delete_commands.append(cmd)
                        elif cmd.upper().startswith('INSERT'):
                            insert_commands.append(cmd)
                
                # Önce DELETE sonra INSERT komutlarını ekle
                sql_commands = delete_commands + insert_commands
                
                if not sql_commands:
                    QMessageBox.warning(self, "Uyarı", "Çalıştırılacak SQL komutu bulunamadı!")
                    return
                
                # İlerleme dialog'u
                progress = QProgressDialog("Veriler aktarılıyor...", "İptal", 0, len(sql_commands), self)
                progress.setWindowModality(Qt.WindowModal)
                progress.setAutoClose(True)
                
                try:
                    # Mevcut transaction'ı temizle
                    try:
                        self.con.rollback()
                    except:
                        pass

                    # Yeni transaction başlat
                    self.con.begin()
                    
                    for i, sql in enumerate(sql_commands):
                        if progress.wasCanceled():
                            self.con.rollback()
                            QMessageBox.warning(self, "İptal", "Veri aktarımı iptal edildi!")
                            return
                        
                        print(f"Çalıştırılıyor: {sql}")  # Debug için SQL komutunu yazdır
                        self.cur.execute(sql)
                        progress.setValue(i + 1)
                    
                    # Transaction'ı commit et
                    self.con.commit()
                    
                    QMessageBox.information(self, "Başarılı", 
                        f"Toplam {len(insert_commands)} kayıt başarıyla aktarıldı!")
                    
                except Exception as e:
                    # Hata durumunda rollback yap
                    try:
                        self.con.rollback()
                    except:
                        pass
                    
                    error_detail = str(e)
                    print("SQL Hatası:", error_detail)
                    QMessageBox.critical(self, "Hata", 
                        f"Veri aktarımı sırasında hata oluştu!\n\n"
                        f"Hata Detayı:\n{error_detail}")
                
        except Exception as e:
            print(f"Veritabanı aktarım hatası: {str(e)}")
            traceback.print_exc()
            QMessageBox.critical(self, "Hata", f"Veri aktarımı sırasında hata oluştu:\n{str(e)}")


    def on_table_button_clicked(self, table_name):
        """Tablo butonlarına tıklandığında çalışır"""
        if self.df is None:
            QMessageBox.warning(self, "Uyarı", "Lütfen önce bir Excel dosyası yükleyin!")
            return

        try:
            # MAAS tablosu için özel işlem
            if table_name == 'MAAS':
                pkno_combo = self.filters.get('Personel Kart No')
                maas_combo = self.filters.get('Maaş')
                
                if not pkno_combo or pkno_combo.currentText() == "Sütun Seçin":
                    QMessageBox.warning(self, "Uyarı", "Lütfen Personel Kart No sütununu seçin!")
                    return
                if not maas_combo or maas_combo.currentText() == "Sütun Seçin":
                    QMessageBox.warning(self, "Uyarı", "Lütfen Maaş sütununu seçin!")
                    return
                
                # SQL oluştur
                sql_commands = ["DELETE FROM MAAS;"]
                for _, row in self.df.iterrows():
                    pkno = row[pkno_combo.currentText()]
                    maas = row[maas_combo.currentText()]
                    
                    if not pd.isna(pkno) and not pd.isna(maas):
                        formatted_pkno = f"'{int(pkno):05d}'"
                        try:
                            maas_value = parse_maas(maas)  # YENİ
                            if maas_value > 0:
                                sql = f"""INSERT INTO MAAS (ID, PKNO, BASTAR, BITTAR, UCRET)
                                        VALUES (
                                            (SELECT COALESCE(MAX(ID), 0) + 1 FROM MAAS),
                                            {formatted_pkno},
                                            '1900-01-01 00:00:00.000',
                                            '2099-12-31 00:00:00.000',
                                            {maas_value}
                                        );"""
                                sql_commands.append(sql)
                        except Exception as e:
                            print(f"Maaş dönüşüm hatası: {str(e)} - Değer: {maas}")
                            continue
                if sql_commands:
                    self.generated_sql = "\n".join(sql_commands)
                    self.show_sql_preview(self.generated_sql, table_name)
                    self.sql_insert_btn.setEnabled(True)
                return
            
            # Referans tablolar için özel işlem
            elif table_name in ['BOLUM', 'GOREV', 'SERVIS', 'DURUM', 'FIRMA', 'SUBE']:
                field_map = {
                    'BOLUM': 'Bölümü',
                    'GOREV': 'Görevi',
                    'SERVIS': 'Servisi',
                    'DURUM': 'Durumu',
                    'FIRMA': 'Şirketi',
                    'SUBE': 'Şube'
                }
                
                # Referans tablo için column_mapping oluştur
                ref_column_mapping = {
                    field_map[table_name]: ['KOD', 'AD']
                }
                
                handler = ReferenceTableHandler(self.df, self.filters, ref_column_mapping)
                try:
                    sql_commands = handler.generate_sql(table_name)
                    if sql_commands:
                        self.generated_sql = "\n".join(sql_commands)
                        self.show_sql_preview(self.generated_sql, table_name)
                        self.sql_insert_btn.setEnabled(True)
                except ValueError as e:
                    QMessageBox.warning(self, "Uyarı", str(e))
                return

            elif table_name == 'KIMLIK':
                handler = KimlikTableHandler(self.df, self.filters, self.column_mapping)
                try:
                    sql_commands = handler.generate_sql(TABLE_SCHEMAS['KIMLIK'])
                    if sql_commands:
                        self.generated_sql = "\n".join(sql_commands)
                        self.show_sql_preview(self.generated_sql, table_name)
                        self.sql_insert_btn.setEnabled(True)
                except ValueError as e:
                    QMessageBox.warning(self, "Uyarı", str(e))
                return

        except Exception as e:
            print(f"HATA - {table_name} işlenirken: {str(e)}")
            traceback.print_exc()
            QMessageBox.critical(self, "Hata", f"{table_name} tablosu işlenirken hata oluştu:\n{str(e)}")
            return

    def show_sql_preview(self, sql, table_name):
        """SQL önizleme ve kaydetme dialog'u"""
        preview = QMessageBox()
        preview.setWindowTitle(f"{table_name} - SQL Önizleme")
        preview.setText(f"Oluşturulan SQL:\n\n{sql[:500]}...")
        preview.setDetailedText(sql)
        preview.setStandardButtons(QMessageBox.Save | QMessageBox.Cancel)
        
        if preview.exec_() == QMessageBox.Save:
            self.save_sql_to_file(sql, table_name)

    def save_sql_to_file(self, sql, table_name):
        """SQL'i dosyaya kaydetme"""
        try:
            file_name, _ = QFileDialog.getSaveFileName(
                self,
                f"{table_name} - SQL Kaydet",
                f"{table_name.lower()}_insert.sql",
                "SQL Files (*.sql)"
            )
            
            if file_name:
                with open(file_name, 'w', encoding='utf-8') as f:
                    f.write(sql)
                QMessageBox.information(self, "Başarılı", f"{table_name} için SQL dosyası kaydedildi!")
            
        except Exception as e:
            QMessageBox.critical(self, "Hata", f"SQL dosyası kaydedilirken hata oluştu:\n{str(e)}")

    def save_mappings(self):
        """Sütun eşleştirmelerini kaydet"""
        try:
            file_name, _ = QFileDialog.getSaveFileName(
                self,
                "Eşleştirmeleri Kaydet",
                "column_mappings.json",
                "JSON Files (*.json)"
            )
            
            if file_name:
                mappings = {}
                for field, combo in self.filters.items():
                    if combo.currentText() != "Sütun Seçin":
                        mappings[field] = combo.currentText()
                
                with open(file_name, 'w', encoding='utf-8') as f:
                    json.dump(mappings, f, ensure_ascii=False, indent=4)
                
                QMessageBox.information(self, "Başarılı", "Eşleştirmeler kaydedildi!")
        
        except Exception as e:
            QMessageBox.critical(self, "Hata", f"Eşleştirmeler kaydedilirken hata oluştu:\n{str(e)}")

    def load_mappings(self):
        """Kaydedilmiş sütun eşleştirmelerini yükle"""
        try:
            file_name, _ = QFileDialog.getOpenFileName(
                self,
                "Eşleştirmeleri Yükle",
                "",
                "JSON Files (*.json)"
            )
            
            if file_name and self.df is not None:
                with open(file_name, 'r', encoding='utf-8') as f:
                    mappings = json.load(f)
                
                excel_headers = list(self.df.columns)
                for field, column in mappings.items():
                    if field in self.filters and column in excel_headers:
                        combo = self.filters[field]
                        index = combo.findText(column)
                        if index >= 0:
                            combo.setCurrentIndex(index)
                
                QMessageBox.information(self, "Başarılı", "Eşleştirmeler yüklendi!")
            
            elif self.df is None:
                QMessageBox.warning(self, "Uyarı", "Önce Excel dosyası yükleyin!")
        
        except Exception as e:
            QMessageBox.critical(self, "Hata", f"Eşleştirmeler yüklenirken hata oluştu:\n{str(e)}")

    def format_value(self, value, field, data_type):
        """Değeri veritabanı tipine uygun formata dönüştür"""
        try:
            if pd.isna(value):
                return 'NULL'
            
            # Sayısal tipler
            if 'INTEGER' in data_type:
                return str(int(float(str(value))))
            elif 'DOUBLE PRECISION' in data_type:
                return str(float(str(value).replace(',', '.')))
            
            # Tarih/zaman
            elif 'TIMESTAMP' in data_type:
                if isinstance(value, pd.Timestamp):
                    return f"'{value.strftime('%Y-%m-%d %H:%M:%S')}'"
                else:
                    try:
                        dt = pd.to_datetime(value)
                        return f"'{dt.strftime('%Y-%m-%d %H:%M:%S')}'"
                    except:
                        return 'NULL'
                    
            # Metin
            elif 'VARCHAR' in data_type or 'CHAR' in data_type:
                cleaned = str(value).replace("'", "''").strip()
                return f"'{cleaned}'" if cleaned else 'NULL'
            
            # Varsayılan
            return f"'{str(value)}'"
        except Exception as e:
            print(f"Değer biçimlendirme hatası ({field}): {str(e)}")
            return 'NULL'

    def on_filter_changed(self, field):
        """Sol panelde bir filtre değiştiğinde çalışır"""
        try:
            combo = self.filters[field]
            selected_column = combo.currentText()
            
            print(f"Filtre değişti: {field} -> '{selected_column}'")
            
            if selected_column != "Sütun Seçin" and self.table.columnCount() > 0:
                # Tablo seçimini temizle
                self.table.clearSelection()
                
                # Seçilen sütunu vurgula
                found = False
                for col in range(self.table.columnCount()):
                    header_item = self.table.horizontalHeaderItem(col)
                    if header_item and header_item.text() == selected_column:
                        print(f"Eşleşme bulundu! Sütun {col} seçiliyor: '{selected_column}'")
                        found = True
                        
                        # Sütunu seç (bu otomatik olarak vurgulayacak)
                        self.table.selectColumn(col)
                        
                        # Görünür hale getir
                        if self.table.rowCount() > 0:
                            self.table.scrollToItem(self.table.item(0, col))
                        break
                
                if not found:
                    print(f"UYARI: '{selected_column}' sütunu tabloda bulunamadı!")
                
        except Exception as e:
            print(f"Filtre değişikliği hatası: {str(e)}")
            traceback.print_exc()

    def on_excel_selection_changed(self):
        """Excel tablosunda seçim değiştiğinde çalışır"""
        try:
            # Seçili sütunları al
            selected_columns = set()
            for item in self.table.selectedItems():
                selected_columns.add(item.column())
            
            # Önce tüm hücrelerin formatını temizle
            for row in range(self.table.rowCount()):
                for col in range(self.table.columnCount()):
                    item = self.table.item(row, col)
                    if item:
                        item.setBackground(QBrush())
            
            # Seçili sütunları işaretle ve renklendir
            for column in selected_columns:
                # Sütun başlığını al
                header_item = self.table.horizontalHeaderItem(column)
                if header_item:
                    # Sütundaki tüm hücreleri renklendir
                    for row in range(self.table.rowCount()):
                        item = self.table.item(row, column)
                        if item:
                            item.setBackground(QBrush(QColor("#e5f3ff")))
                
        except Exception as e:
            print(f"Seçim değişikliği hatası: {str(e)}")
            traceback.print_exc()

    def get_sgk_type(self):
        """SGK türünü al"""
        return self.sgk_combo.currentText()

    def on_save_clicked(self):
        try:
            # Diğer alanların değerlerini al
            ps = self.ps_edit.text()
            pkno = self.pkno_edit.text()
            # ... diğer alanlar ...
            
            # Medeni hal değerini al
            medhal = self.get_medhal()
            
            # SQL sorgusunu oluştur
            sql = f"""
            INSERT INTO KIMLIK (PS, PKNO, ..., MEDHAL)
            VALUES ({ps}, '{pkno}', ..., '{medhal}');
            """
            
            # SQL'i çalıştır
            # ... mevcut kod ...
            
        except Exception as e:
            QMessageBox.critical(self, "Hata", f"Kayıt sırasında hata oluştu: {str(e)}")

    def get_medhal(self):
        """Medeni hal değerini al"""
        return self.medhal_combo.currentText()

    def create_excel_template(self):
        """Excel şablonu oluştur"""
        try:
            # Dosya kaydetme dialogu
            file_name, _ = QFileDialog.getSaveFileName(
                self,
                "Excel Şablonunu Kaydet",
                "personel_aktarim_sablonu.xlsx",
                "Excel Files (*.xlsx)"
            )
            
            if not file_name:
                return
                
            # Sütun açıklamaları - Görseldeki sıraya göre
            column_descriptions = {
                # Zorunlu Alanlar
                'Personel Kart No': '5 haneli personel kartı numarası (Zorunlu alan)',
                'Adı': 'Personelin adı (Zorunlu alan)',
                'Soyadı': 'Personelin soyadı (Zorunlu alan)',
                'Grubu': 'Çalışma saatlerine göre personel grubu. Mesai saatleri, vardiyalar veya esnek çalışma gibi faktörlere göre gruplandırma yapılabilir. Tüm personelin çalışma saatleri aynı ise tek grup yeterlidir. (Zorunlu alan)',
                'Bölümü': 'Çalıştığı bölüm (Zorunlu alan)',
                'Maaş': 'Aylık brüt maaş (TL) (Zorunlu alan)',
                'Durumu': 'Personel çalışma durumu (Çalışanlar/İşten Ayrılanlar) (Zorunlu alan)',
                'Doğum Tarihi': 'Doğum tarihi (GG.AA.YYYY formatında) (Zorunlu alan)',
                'İşe Giriş Tarihi': 'İşe başlama tarihi (GG.AA.YYYY formatında) (Zorunlu alan)',
                
                # İsteğe Bağlı Alanlar
                'İşten Çıkış Tarihi': 'İşten ayrılma tarihi (GG.AA.YYYY formatında, varsa)',
                'TC Kimlik No': '11 haneli TC Kimlik numarası',
                'Görevi': 'İş pozisyonu',
                'Servisi': 'Çalıştığı servis',
                'Firmasi': 'Çalıştığı firma',
                'Şubesi': 'Çalıştığı şube',
                'Doğum Yeri': 'Doğum yeri il/ilçe',
                'GSM': 'Cep telefonu numarası (10 haneli, başında 0 olmadan. Örn: 5551234567)',
                'Ev Telefonu': 'Ev telefonu numarası (10 haneli, başında 0 olmadan)',
                'Adres': 'İkamet adresi (En fazla 75 karakter)',
                'İl': 'İkamet ettiği il',
                'İlçe': 'İkamet ettiği ilçe',
                'Cinsiyet': 'Cinsiyet (E/K)',
                'Medeni Hali': 'Medeni hal (Evli/Bekar/Dul)',
                'Uyruk': 'Uyruğu (T.C/K.K.T.C/Diğer)',
                'SGK No': 'SGK sicil numarası',
                'SGK Türü': 'SGK türü (4A/4B/4C)',
                'Kullandığı İzin': 'Geçmişte kullandığı yıllık izin gün sayısı',
                'Terminal Kart No': 'Terminal kart numarası',
                'Şifre': 'Personel sistem şifresi'
            }
            
            # Örnek veri - Görselde belirtilen sırada
            example_data = {
                # Zorunlu Alanlar
                'Personel Kart No': ['00001', '00002'],
                'Adı': ['Ahmet', 'Mehmet'],
                'Soyadı': ['YILMAZ', 'DEMİR'],
                'Grubu': ['NORMAL MESAİ', 'VARDIYA'],
                'Bölümü': ['ÜRETİM', 'MUHASEBE'],
                'Maaş': [17000, 22000],
                'Durumu': ['Çalışanlar', 'Çalışanlar'],
                'Doğum Tarihi': ['01.05.1985', '15.08.1990'],
                'İşe Giriş Tarihi': ['01.01.2023', '15.03.2023'],
                
                # İsteğe Bağlı Alanlar
                'İşten Çıkış Tarihi': ['', ''],
                'TC Kimlik No': ['12345678901', '98765432109'],
                'Görevi': ['İŞÇİ', 'MUHASEBE UZMANI'],
                'Servisi': ['MONTAJ', 'FİNANS'],
                'Firmasi': ['MERKEZ', 'MERKEZ'],
                'Şubesi': ['MERKEZ', 'MERKEZ'],
                'Doğum Yeri': ['KONYA', 'ANKARA'],
                'GSM': ['5551234567', '5559876543'],
                'Ev Telefonu': ['3321234567', '3329876543'],
                'Adres': ['Örnek Mah. 123 Sok. No:4/5 Selçuklu/KONYA', 'Yeni Mah. 456 Cad. No:8/3 Meram/KONYA'],
                'İl': ['KONYA', 'KONYA'],
                'İlçe': ['SELÇUKLU', 'MERAM'],
                'Cinsiyet': ['E', 'E'],
                'Medeni Hali': ['Evli', 'Bekar'],
                'Uyruk': ['T.C', 'T.C'],
                'SGK No': ['12345678901', '98765432109'],
                'SGK Türü': ['4A', '4A'],
                'Kullandığı İzin': [0, 0],
                'Terminal Kart No': ['', ''],
                'Şifre': ['', '']
            }
            
            # DataFrame oluştur
            df = pd.DataFrame(example_data)
            
            # Excel yazıcı
            with pd.ExcelWriter(file_name, engine='xlsxwriter') as writer:
                # Veri sayfası
                df.to_excel(writer, sheet_name='Veriler', index=False)
                workbook = writer.book
                worksheet = writer.sheets['Veriler']
                
                # Başlık formatı
                header_format = workbook.add_format({
                    'bold': True,
                    'bg_color': '#4472C4',
                    'font_color': 'white',
                    'border': 1
                })
                
                # Zorunlu alan formatı
                required_header_format = workbook.add_format({
                    'bold': True,
                    'bg_color': '#70AD47',  # Yeşil
                    'font_color': 'white',
                    'border': 1
                })
                
                # Sütun başlıklarını formatla
                for col_num, value in enumerate(df.columns.values):
                    format_to_use = required_header_format if "Zorunlu" in column_descriptions.get(value, "") else header_format
                    worksheet.write(0, col_num, value, format_to_use)
                    worksheet.set_column(col_num, col_num, 20)  # Sütun genişliği
                
                # Açıklamalar sayfası
                worksheet2 = workbook.add_worksheet('Açıklamalar')
                
                # Açıklama başlık formatı - Zorunlu
                req_desc_header_format = workbook.add_format({
                    'bold': True,
                    'bg_color': '#70AD47',  # Yeşil
                    'font_color': 'white',
                    'border': 1
                })
                
                # Açıklama başlık formatı - İsteğe Bağlı
                opt_desc_header_format = workbook.add_format({
                    'bold': True,
                    'bg_color': '#4472C4',  # Mavi
                    'font_color': 'white',
                    'border': 1
                })
                
                # Açıklama içerik formatı
                desc_format = workbook.add_format({
                    'text_wrap': True,
                    'valign': 'top',
                    'border': 1
                })
                
                # Başlıkları yaz
                worksheet2.write(0, 0, 'Zorunlu Alanlar', req_desc_header_format)
                worksheet2.write(0, 1, 'Açıklama', req_desc_header_format)
                
                # Sütun genişlikleri
                worksheet2.set_column('A:A', 25)
                worksheet2.set_column('B:B', 60)
                
                # Zorunlu alanları yaz
                row = 1
                for field, description in column_descriptions.items():
                    if "Zorunlu" in description:
                        worksheet2.write(row, 0, field, desc_format)
                        worksheet2.write(row, 1, description, desc_format)
                        row += 1
                
                # İsteğe bağlı alanlar başlık
                row += 1
                worksheet2.write(row, 0, 'İsteğe Bağlı Alanlar', opt_desc_header_format)
                worksheet2.write(row, 1, 'Açıklama', opt_desc_header_format)
                row += 1
                
                # İsteğe bağlı alanları yaz
                for field, description in column_descriptions.items():
                    if "Zorunlu" not in description:
                        worksheet2.write(row, 0, field, desc_format)
                        worksheet2.write(row, 1, description, desc_format)
                        row += 1
            
            QMessageBox.information(self, "Başarılı", "Excel şablonu oluşturuldu!")
            
        except Exception as e:
            print(f"Şablon oluşturma hatası: {str(e)}")
            traceback.print_exc()
            QMessageBox.critical(self, "Hata", f"Excel şablonu oluşturulurken hata oluştu:\n{str(e)}")

if __name__ == '__main__':
    try:
        sys.excepthook = exception_hook
        app = QApplication(sys.argv)
        app.setStyle('Fusion')
        ex = PersonelAktarim()
        ex.show()
        sys.exit(app.exec_())
    except Exception as e:
        print(f"Ana uygulama hatası: {str(e)}")
        traceback.print_exc()
        if QApplication.instance():
            QMessageBox.critical(None, "Kritik Hata", f"Uygulama çalıştırılamadı:\n{str(e)}")
        sys.exit(1) 