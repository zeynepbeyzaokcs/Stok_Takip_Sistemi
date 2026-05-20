# =========================================================
# GEREKLİ KÜTÜPHANELER
# =========================================================

import sys
import os
import sqlite3

from PyQt5.QtWidgets import *
from PyQt5.QtCore import Qt

from openpyxl import Workbook, load_workbook
from datetime import datetime


# =========================================================
# VERİTABANI DOSYA YOLU
# =========================================================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "ticaret.db")


# =========================================================
# VERİTABANI HAZIRLA
# =========================================================

def veritabani_hazirla():

    baglanti = sqlite3.connect(DB_PATH)
    cursor = baglanti.cursor()

    # -----------------------------------------------------
    # ÜRÜNLER TABLOSU
    # -----------------------------------------------------

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS urunler (

            id INTEGER PRIMARY KEY AUTOINCREMENT,
            barkod TEXT UNIQUE,
            urun_adi TEXT,
            stok_miktari INTEGER,
            fiyat REAL
        )
    """)

    # -----------------------------------------------------
    # SATIŞLAR TABLOSU
    # -----------------------------------------------------

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS satislar (

            id INTEGER PRIMARY KEY AUTOINCREMENT,
            urun_id INTEGER,
            miktar INTEGER,
            toplam_tutar REAL,
            tarih TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    # -----------------------------------------------------
    # ÖRNEK VERİLER
    # -----------------------------------------------------

    cursor.execute("SELECT COUNT(*) FROM urunler")

    if cursor.fetchone()[0] == 0:

        ornekler = [

            ("1001", "Laptop", 5, 25000),
            ("1002", "Mouse", 50, 450),
            ("1003", "Klavye", 8, 1200),
            ("1004", "Kulaklık", 20, 900),
            ("1005", "Monitör", 15, 5000)

        ]

        cursor.executemany("""
            INSERT INTO urunler
            (barkod, urun_adi, stok_miktari, fiyat)
            VALUES (?,?,?,?)
        """, ornekler)

    baglanti.commit()
    baglanti.close()


# =========================================================
# ANA SAYFA
# =========================================================

class AnaSayfa(QMainWindow):

    def __init__(self):

        super().__init__()

        self.setWindowTitle("Stok ve Satış Takip Sistemi")
        self.setGeometry(200, 100, 1200, 700)

        # -------------------------------------------------
        # ANA WIDGET
        # -------------------------------------------------

        ana_widget = QWidget()
        self.setCentralWidget(ana_widget)

        ana_layout = QHBoxLayout()

        # =================================================
        # SOL MENÜ
        # =================================================

        sol_menu = QVBoxLayout()

        self.btn_dashboard = QPushButton("🏠 Ana Sayfa")
        self.btn_urun = QPushButton("📦 Ürün Yönetimi")
        self.btn_satis = QPushButton("💰 Satış Yap")

        self.btn_excel_aktar = QPushButton("📤 Excel'e Aktar")
        self.btn_excel_al = QPushButton("📥 Excel'den Ürün Al")
        self.btn_rapor = QPushButton("📊 Satış Raporu")

        self.btn_cikis = QPushButton("❌ Çıkış")

        # -------------------------------------------------
        # BUTON STİLİ
        # -------------------------------------------------

        buton_stil = """
            padding: 10px;
            font-size: 14px;
            text-align: left;
        """

        self.btn_dashboard.setStyleSheet(buton_stil)
        self.btn_urun.setStyleSheet(buton_stil)
        self.btn_satis.setStyleSheet(buton_stil)

        self.btn_excel_aktar.setStyleSheet(buton_stil)
        self.btn_excel_al.setStyleSheet(buton_stil)
        self.btn_rapor.setStyleSheet(buton_stil)

        self.btn_cikis.setStyleSheet("""
            padding: 10px;
            font-size: 14px;
            background-color: #E74C3C;
            color: white;
        """)

        # -------------------------------------------------
        # MENÜYE EKLE
        # -------------------------------------------------

        sol_menu.addWidget(self.btn_dashboard)
        sol_menu.addWidget(self.btn_urun)
        sol_menu.addWidget(self.btn_satis)

        sol_menu.addWidget(self.btn_excel_aktar)
        sol_menu.addWidget(self.btn_excel_al)
        sol_menu.addWidget(self.btn_rapor)

        sol_menu.addStretch()

        sol_menu.addWidget(self.btn_cikis)

        # =================================================
        # SAYFALAR
        # =================================================

        self.sayfalar = QStackedWidget()

        self.sayfa_dashboard = self.dashboard_olustur()
        self.sayfa_urun = self.urun_sayfasi_olustur()
        self.sayfa_satis = self.satis_sayfasi_olustur()

        self.sayfalar.addWidget(self.sayfa_dashboard)
        self.sayfalar.addWidget(self.sayfa_urun)
        self.sayfalar.addWidget(self.sayfa_satis)

        # -------------------------------------------------
        # ANA LAYOUT
        # -------------------------------------------------

        ana_layout.addLayout(sol_menu, 1)
        ana_layout.addWidget(self.sayfalar, 4)

        ana_widget.setLayout(ana_layout)

        # =================================================
        # EVENTLER
        # =================================================

        self.btn_dashboard.clicked.connect(
            lambda: self.sayfa_degistir(0)
        )

        self.btn_urun.clicked.connect(
            lambda: self.sayfa_degistir(1)
        )

        self.btn_satis.clicked.connect(
            lambda: self.sayfa_degistir(2)
        )

        self.btn_excel_aktar.clicked.connect(
            self.excel_aktar
        )

        self.btn_excel_al.clicked.connect(
            self.excelden_urun_al
        )

        self.btn_rapor.clicked.connect(
            self.satis_raporu_olustur
        )

        self.btn_cikis.clicked.connect(
            self.close
        )

        # -------------------------------------------------
        # İLK YÜKLEME
        # -------------------------------------------------

        self.kritik_stok_yukle()
        self.tum_urunleri_yukle()

    # =====================================================
    # SAYFA DEĞİŞTİR
    # =====================================================

    def sayfa_degistir(self, index):

        self.sayfalar.setCurrentIndex(index)

        if index == 0:
            self.kritik_stok_yukle()

        elif index == 1:
            self.tum_urunleri_yukle()

    # =====================================================
    # DASHBOARD
    # =====================================================

    def dashboard_olustur(self):

        widget = QWidget()

        layout = QVBoxLayout()

        baslik = QLabel(
            "Kritik Stok Seviyesindeki Ürünler"
        )

        baslik.setStyleSheet("""
            font-size: 18px;
            font-weight: bold;
            color: red;
        """)

        self.tablo_stok = QTableWidget()

        self.tablo_stok.setColumnCount(4)

        self.tablo_stok.setHorizontalHeaderLabels([
            "Barkod",
            "Ürün Adı",
            "Stok",
            "Fiyat"
        ])

        self.tablo_stok.horizontalHeader().setSectionResizeMode(
            QHeaderView.Stretch
        )

        layout.addWidget(baslik)
        layout.addWidget(self.tablo_stok)

        widget.setLayout(layout)

        return widget

    # =====================================================
    # ÜRÜN SAYFASI
    # =====================================================

    def urun_sayfasi_olustur(self):

        widget = QWidget()

        layout = QVBoxLayout()

        # -------------------------------------------------
        # FORM
        # -------------------------------------------------

        form = QHBoxLayout()

        self.input_barkod = QLineEdit()
        self.input_barkod.setPlaceholderText("Barkod")

        self.input_ad = QLineEdit()
        self.input_ad.setPlaceholderText("Ürün Adı")

        self.input_stok = QLineEdit()
        self.input_stok.setPlaceholderText("Stok")

        self.input_fiyat = QLineEdit()
        self.input_fiyat.setPlaceholderText("Fiyat")

        btn_ekle = QPushButton("Ürün Ekle")

        btn_ekle.setStyleSheet("""
            background-color: #3498DB;
            color: white;
            font-weight: bold;
        """)

        btn_ekle.clicked.connect(self.urun_ekle)

        form.addWidget(self.input_barkod)
        form.addWidget(self.input_ad)
        form.addWidget(self.input_stok)
        form.addWidget(self.input_fiyat)
        form.addWidget(btn_ekle)

        # -------------------------------------------------
        # TABLO
        # -------------------------------------------------

        self.tablo_urunler = QTableWidget()

        self.tablo_urunler.setColumnCount(4)

        self.tablo_urunler.setHorizontalHeaderLabels([
            "Barkod",
            "Ürün",
            "Stok",
            "Fiyat"
        ])

        self.tablo_urunler.horizontalHeader().setSectionResizeMode(
            QHeaderView.Stretch
        )

        layout.addLayout(form)
        layout.addWidget(self.tablo_urunler)

        widget.setLayout(layout)

        return widget

    # =====================================================
    # SATIŞ SAYFASI
    # =====================================================

    def satis_sayfasi_olustur(self):

        widget = QWidget()

        layout = QVBoxLayout()

        # -------------------------------------------------
        # BAŞLIK
        # -------------------------------------------------

        baslik = QLabel("SATIŞ YAP")

        baslik.setAlignment(Qt.AlignCenter)

        baslik.setStyleSheet("""
            font-size: 24px;
            font-weight: bold;
            margin-top: 20px;
            margin-bottom: 30px;
        """)

        # -------------------------------------------------
        # BARKOD
        # -------------------------------------------------

        self.satis_barkod = QLineEdit()

        self.satis_barkod.setPlaceholderText(
            "Barkod Okutun veya Yazın"
        )

        self.satis_barkod.setMinimumHeight(40)

        # -------------------------------------------------
        # MİKTAR
        # -------------------------------------------------

        self.satis_miktar = QLineEdit()

        self.satis_miktar.setPlaceholderText(
            "Miktar"
        )

        self.satis_miktar.setMinimumHeight(40)

        # -------------------------------------------------
        # SATIŞ BUTONU
        # -------------------------------------------------

        btn_satis = QPushButton("Satışı Tamamla")

        btn_satis.setMinimumHeight(45)

        btn_satis.setStyleSheet("""
            background-color: #2ECC71;
            color: white;
            font-weight: bold;
            font-size: 15px;
        """)

        btn_satis.clicked.connect(self.satis_yap)

        # -------------------------------------------------
        # LAYOUT
        # -------------------------------------------------

        layout.addWidget(baslik)

        layout.addWidget(self.satis_barkod)

        layout.addWidget(self.satis_miktar)

        layout.addWidget(btn_satis)

        layout.addStretch()

        widget.setLayout(layout)

        return widget

    # =====================================================
    # KRİTİK STOK
    # =====================================================

    def kritik_stok_yukle(self):

        baglanti = sqlite3.connect(DB_PATH)
        cursor = baglanti.cursor()

        cursor.execute("""
            SELECT barkod, urun_adi, stok_miktari, fiyat
            FROM urunler
            WHERE stok_miktari < 10
        """)

        veriler = cursor.fetchall()

        self.tablo_stok.setRowCount(len(veriler))

        for satir_index, satir_veri in enumerate(veriler):

            for sutun_index, deger in enumerate(satir_veri):

                self.tablo_stok.setItem(
                    satir_index,
                    sutun_index,
                    QTableWidgetItem(str(deger))
                )

        baglanti.close()

    # =====================================================
    # TÜM ÜRÜNLERİ YÜKLE
    # =====================================================

    def tum_urunleri_yukle(self):

        baglanti = sqlite3.connect(DB_PATH)
        cursor = baglanti.cursor()

        cursor.execute("""
            SELECT barkod, urun_adi, stok_miktari, fiyat
            FROM urunler
        """)

        veriler = cursor.fetchall()

        self.tablo_urunler.setRowCount(len(veriler))

        for satir_index, satir_veri in enumerate(veriler):

            for sutun_index, deger in enumerate(satir_veri):

                self.tablo_urunler.setItem(
                    satir_index,
                    sutun_index,
                    QTableWidgetItem(str(deger))
                )

        baglanti.close()

    # =====================================================
    # ÜRÜN EKLE
    # =====================================================

    def urun_ekle(self):

        barkod = self.input_barkod.text()
        ad = self.input_ad.text()
        stok = self.input_stok.text()
        fiyat = self.input_fiyat.text()

        if not all([barkod, ad, stok, fiyat]):

            QMessageBox.warning(
                self,
                "Hata",
                "Tüm alanları doldurun!"
            )

            return

        try:

            baglanti = sqlite3.connect(DB_PATH)
            cursor = baglanti.cursor()

            cursor.execute("""
                INSERT INTO urunler
                (barkod, urun_adi, stok_miktari, fiyat)
                VALUES (?,?,?,?)
            """, (
                barkod,
                ad,
                int(stok),
                float(fiyat)
            ))

            baglanti.commit()
            baglanti.close()

            self.input_barkod.clear()
            self.input_ad.clear()
            self.input_stok.clear()
            self.input_fiyat.clear()

            self.tum_urunleri_yukle()

            QMessageBox.information(
                self,
                "Başarılı",
                "Ürün başarıyla eklendi!"
            )

        except sqlite3.IntegrityError:

            QMessageBox.warning(
                self,
                "Hata",
                "Bu barkod zaten mevcut!"
            )

        except Exception as e:

            QMessageBox.critical(
                self,
                "Hata",
                str(e)
            )

    # =====================================================
    # SATIŞ YAP
    # =====================================================

    def satis_yap(self):

        barkod = self.satis_barkod.text()
        miktar_text = self.satis_miktar.text()

        if not barkod or not miktar_text:

            QMessageBox.warning(
                self,
                "Hata",
                "Bilgileri doldurun!"
            )

            return

        try:

            miktar = int(miktar_text)

            baglanti = sqlite3.connect(DB_PATH)
            cursor = baglanti.cursor()

            cursor.execute("""
                SELECT id, stok_miktari, fiyat
                FROM urunler
                WHERE barkod=?
            """, (barkod,))

            urun = cursor.fetchone()

            if not urun:

                QMessageBox.warning(
                    self,
                    "Hata",
                    "Ürün bulunamadı!"
                )

                return

            urun_id, stok, fiyat = urun

            if stok < miktar:

                QMessageBox.warning(
                    self,
                    "Hata",
                    f"Yetersiz stok! Mevcut stok: {stok}"
                )

                return

            yeni_stok = stok - miktar

            cursor.execute("""
                UPDATE urunler
                SET stok_miktari=?
                WHERE id=?
            """, (
                yeni_stok,
                urun_id
            ))

            toplam = fiyat * miktar

            cursor.execute("""
                INSERT INTO satislar
                (urun_id, miktar, toplam_tutar)
                VALUES (?,?,?)
            """, (
                urun_id,
                miktar,
                toplam
            ))

            baglanti.commit()
            baglanti.close()

            self.satis_barkod.clear()
            self.satis_miktar.clear()

            self.tum_urunleri_yukle()
            self.kritik_stok_yukle()

            QMessageBox.information(
                self,
                "Başarılı",
                f"Satış tamamlandı!\nToplam Tutar: {toplam} TL"
            )

        except Exception as e:

            QMessageBox.critical(
                self,
                "Hata",
                str(e)
            )

    # =====================================================
    # EXCEL AKTAR
    # =====================================================

    def excel_aktar(self):

        try:

            dosya_yolu, _ = QFileDialog.getSaveFileName(
                self,
                "Excel Kaydet",
                "urunler.xlsx",
                "Excel Dosyası (*.xlsx)"
            )

            if not dosya_yolu:
                return

            baglanti = sqlite3.connect(DB_PATH)
            cursor = baglanti.cursor()

            cursor.execute("""
                SELECT barkod, urun_adi, stok_miktari, fiyat
                FROM urunler
            """)

            veriler = cursor.fetchall()

            workbook = Workbook()
            sheet = workbook.active

            sheet.title = "Ürünler"

            basliklar = [
                "Barkod",
                "Ürün",
                "Stok",
                "Fiyat"
            ]

            for col, baslik in enumerate(basliklar, 1):

                sheet.cell(
                    row=1,
                    column=col,
                    value=baslik
                )

            for row_index, row_data in enumerate(veriler, 2):

                for col_index, value in enumerate(row_data, 1):

                    sheet.cell(
                        row=row_index,
                        column=col_index,
                        value=value
                    )

            workbook.save(dosya_yolu)

            QMessageBox.information(
                self,
                "Başarılı",
                "Excel dosyası oluşturuldu!"
            )

        except Exception as e:

            QMessageBox.critical(
                self,
                "Hata",
                str(e)
            )

    # =====================================================
    # EXCELDEN ÜRÜN AL
    # =====================================================

    def excelden_urun_al(self):

        try:

            dosya_yolu, _ = QFileDialog.getOpenFileName(
                self,
                "Excel Dosyası Seç",
                "",
                "Excel Dosyası (*.xlsx)"
            )

            if not dosya_yolu:
                return

            workbook = load_workbook(dosya_yolu)
            sheet = workbook.active

            baglanti = sqlite3.connect(DB_PATH)
            cursor = baglanti.cursor()

            for row in sheet.iter_rows(
                min_row=2,
                values_only=True
            ):

                barkod = str(row[0])
                ad = row[1]
                stok = int(row[2])
                fiyat = float(row[3])

                try:

                    cursor.execute("""
                        INSERT INTO urunler
                        (barkod, urun_adi, stok_miktari, fiyat)
                        VALUES (?,?,?,?)
                    """, (
                        barkod,
                        ad,
                        stok,
                        fiyat
                    ))

                except:
                    pass

            baglanti.commit()
            baglanti.close()

            self.tum_urunleri_yukle()

            QMessageBox.information(
                self,
                "Başarılı",
                "Excel verileri sisteme aktarıldı!"
            )

        except Exception as e:

            QMessageBox.critical(
                self,
                "Hata",
                str(e)
            )

    # =====================================================
    # SATIŞ RAPORU
    # =====================================================

    def satis_raporu_olustur(self):

        try:

            dosya_adi = f"satis_raporu_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

            dosya_yolu, _ = QFileDialog.getSaveFileName(
                self,
                "Rapor Kaydet",
                dosya_adi,
                "Excel Dosyası (*.xlsx)"
            )

            if not dosya_yolu:
                return

            baglanti = sqlite3.connect(DB_PATH)
            cursor = baglanti.cursor()

            cursor.execute("""
                SELECT
                    u.urun_adi,
                    s.miktar,
                    s.toplam_tutar,
                    s.tarih

                FROM satislar s

                JOIN urunler u
                ON s.urun_id = u.id
            """)

            veriler = cursor.fetchall()

            workbook = Workbook()
            sheet = workbook.active

            sheet.title = "Satış Raporu"

            basliklar = [
                "Ürün",
                "Miktar",
                "Toplam Tutar",
                "Tarih"
            ]

            for col, baslik in enumerate(basliklar, 1):

                sheet.cell(
                    row=1,
                    column=col,
                    value=baslik
                )

            for row_index, row_data in enumerate(veriler, 2):

                for col_index, value in enumerate(row_data, 1):

                    sheet.cell(
                        row=row_index,
                        column=col_index,
                        value=value
                    )

            workbook.save(dosya_yolu)

            QMessageBox.information(
                self,
                "Başarılı",
                "Satış raporu oluşturuldu!"
            )

        except Exception as e:

            QMessageBox.critical(
                self,
                "Hata",
                str(e)
            )


# =========================================================
# GİRİŞ EKRANI
# =========================================================

class LoginEkrani(QWidget):

    def __init__(self):

        super().__init__()

        veritabani_hazirla()

        self.setWindowTitle("Sistem Girişi")
        self.setFixedSize(350, 250)

        layout = QVBoxLayout()

        layout.setAlignment(Qt.AlignCenter)

        # -------------------------------------------------
        # BAŞLIK
        # -------------------------------------------------

        label = QLabel("""
HOŞ GELDİNİZ

Lütfen giriş yapın
        """)

        label.setAlignment(Qt.AlignCenter)

        label.setStyleSheet("""
            font-size: 18px;
            font-weight: bold;
        """)

        # -------------------------------------------------
        # KULLANICI ADI
        # -------------------------------------------------

        self.input_kullanici = QLineEdit()

        self.input_kullanici.setPlaceholderText(
            "Kullanıcı Adı (admin)"
        )

        # -------------------------------------------------
        # ŞİFRE
        # -------------------------------------------------

        self.input_sifre = QLineEdit()

        self.input_sifre.setPlaceholderText(
            "Şifre (1234)"
        )

        self.input_sifre.setEchoMode(
            QLineEdit.Password
        )

        # -------------------------------------------------
        # GİRİŞ BUTONU
        # -------------------------------------------------

        btn_giris = QPushButton("Giriş Yap")

        btn_giris.setStyleSheet("""
            background-color: #2ECC71;
            color: white;
            font-weight: bold;
            padding: 10px;
        """)

        btn_giris.clicked.connect(
            self.giris_kontrol
        )

        # -------------------------------------------------
        # LAYOUT
        # -------------------------------------------------

        layout.addWidget(label)
        layout.addWidget(self.input_kullanici)
        layout.addWidget(self.input_sifre)
        layout.addWidget(btn_giris)

        self.setLayout(layout)

    # =====================================================
    # GİRİŞ KONTROL
    # =====================================================

    def giris_kontrol(self):

        kullanici = self.input_kullanici.text()
        sifre = self.input_sifre.text()

        if kullanici == "admin" and sifre == "1234":

            self.ana_pencere = AnaSayfa()
            self.ana_pencere.show()

            self.close()

        else:

            QMessageBox.warning(
                self,
                "Hata",
                "Kullanıcı adı veya şifre yanlış!"
            )


# =========================================================
# PROGRAMI ÇALIŞTIR
# =========================================================

if __name__ == "__main__":

    app = QApplication(sys.argv)

    app.setStyle("Fusion")

    pencere = LoginEkrani()

    pencere.show()

    sys.exit(app.exec_())