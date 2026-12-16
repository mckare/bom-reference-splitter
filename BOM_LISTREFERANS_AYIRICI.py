# 2026 Mehmet ÇAY

import sys
import re
import pandas as pd
from PyQt5.QtWidgets import (QApplication, QWidget, QVBoxLayout, QHBoxLayout,
                             QLabel, QTextEdit, QPushButton, QFileDialog,
                             QTableWidget, QTableWidgetItem, QHeaderView, QMessageBox)
from PyQt5.QtGui import QFont

class TopluBOMAraci(QWidget):
    def __init__(self):
        super().__init__()
        self.arayuzu_kur()

    def arayuzu_kur(self):
        self.setWindowTitle('Toplu BOM Referans Çözücü')
        self.resize(900, 700)

        ana_layout = QVBoxLayout()

        # --- Girdi Alanı ---
        ana_layout.addWidget(QLabel("Excel Sütununu Kopyalayıp Buraya Yapıştırın (Her satır ayrı hesaplanır):"))
        self.txt_girdi = QTextEdit()
        self.txt_girdi.setFont(QFont("Arial", 10))
        self.txt_girdi.setMaximumHeight(100)
        ana_layout.addWidget(self.txt_girdi)

        # --- İşlem Butonları ---
        btn_layout = QHBoxLayout()
        
        self.btn_metinden_isle = QPushButton("Metin Kutusundan İşle")
        self.btn_metinden_isle.setStyleSheet("background-color: #2b78e4; color: white; font-weight: bold; height: 35px;")
        self.btn_metinden_isle.clicked.connect(self.metinden_isle)
        btn_layout.addWidget(self.btn_metinden_isle)

        self.btn_dosya_sec = QPushButton("Excel Dosyası Yükle (.xlsx)")
        self.btn_dosya_sec.setStyleSheet("background-color: #388e3c; color: white; font-weight: bold; height: 35px;")
        self.btn_dosya_sec.clicked.connect(self.excelden_yukle)
        btn_layout.addWidget(self.btn_dosya_sec)
        
        ana_layout.addLayout(btn_layout)

        # --- Tablo (Çıktı Alanı) ---
        ana_layout.addWidget(QLabel("İşlem Sonuçları:"))
        self.tablo = QTableWidget()
        self.tablo.setColumnCount(4)
        self.tablo.setHorizontalHeaderLabels(["Orijinal Veri", "Referans Adedi", "Açılmış Referanslar (Virgüllü)", "Uyarı"])
        # Sütun genişlikleri ayarı
        self.tablo.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeToContents)
        self.tablo.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeToContents)
        self.tablo.horizontalHeader().setSectionResizeMode(2, QHeaderView.Stretch)
        self.tablo.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeToContents)
        ana_layout.addWidget(self.tablo)

        # --- Dışa Aktarma Butonları ---
        disa_aktar_layout = QHBoxLayout()
        
        self.btn_kopyala = QPushButton("Tabloyu Panoya Kopyala (Excel'e Yapıştırmak İçin)")
        self.btn_kopyala.setMinimumHeight(40)
        self.btn_kopyala.clicked.connect(self.panoya_kopyala)
        disa_aktar_layout.addWidget(self.btn_kopyala)

        self.btn_excel_kaydet = QPushButton("Sonuçları Excel Olarak Kaydet")
        self.btn_excel_kaydet.setStyleSheet("background-color: #e65100; color: white; font-weight: bold;")
        self.btn_excel_kaydet.setMinimumHeight(40)
        self.btn_excel_kaydet.clicked.connect(self.excel_kaydet)
        disa_aktar_layout.addWidget(self.btn_excel_kaydet)

        ana_layout.addLayout(disa_aktar_layout)
        self.setLayout(ana_layout)

    @staticmethod
    def metni_duzenle(metin):
        # Bölünmez boşluk, sekme ve satır sonlarını boşluğa çevir
        metin = re.sub(r'[\u00a0\t\r\n]', ' ', metin)
        # Farklı tire karakterlerini normal tireye çevir
        return re.sub(r'[\u2010\u2011\u2013\u2014\u2212]', '-', metin).strip()

    def referansi_coz(self, metin):
        """Referansları açar; (adet, açılmış metin, uyarı) döndürür."""
        if not isinstance(metin, str) or metin.strip() == "":
            return 0, "", ""

        metin = self.metni_duzenle(metin)
        tekil_referanslar = []
        uyarilar = []

        for eslesme in re.finditer(r'([A-Za-z]+)([0-9]+)(?: *- *([A-Za-z]*)([0-9]+))?', metin):
            harf, baslangic_str, bitis_harfi, bitis_str = eslesme.groups()
            baslangic = int(baslangic_str)

            if bitis_str is None:
                # Tekil referans: R1
                tekil_referanslar.append(f"{harf}{baslangic}")
                continue

            # Aralık: R1-R5 veya R1-5
            bitis = int(bitis_str)
            bitis_harfi = bitis_harfi or harf
            if bitis_harfi.lower() == harf.lower() and bitis >= baslangic:
                for i in range(baslangic, bitis + 1):
                    tekil_referanslar.append(f"{harf}{i}")
            else:
                # Ters veya karışık aralık: açma, iki ucu yaz ve uyar
                tekil_referanslar.append(f"{harf}{baslangic}")
                tekil_referanslar.append(f"{bitis_harfi}{bitis}")
                uyarilar.append(f"Kontrol et: {eslesme.group(0)}")

        if not tekil_referanslar:
            uyarilar.append("Referans bulunamadı")

        return len(tekil_referanslar), ", ".join(tekil_referanslar), "  ".join(uyarilar)

    def tabloyu_doldur(self, veri_listesi):
        self.tablo.setRowCount(0) # Tabloyu temizle
        
        for satir_metni in veri_listesi:
            satir_metni = self.metni_duzenle(str(satir_metni))
            if not satir_metni: 
                continue
                
            adet, acilmis_metin, uyari = self.referansi_coz(satir_metni)
            
            row_position = self.tablo.rowCount()
            self.tablo.insertRow(row_position)
            
            self.tablo.setItem(row_position, 0, QTableWidgetItem(satir_metni))
            self.tablo.setItem(row_position, 1, QTableWidgetItem(str(adet)))
            self.tablo.setItem(row_position, 2, QTableWidgetItem(acilmis_metin))
            self.tablo.setItem(row_position, 3, QTableWidgetItem(uyari))

    def metinden_isle(self):
        ham_metin = self.txt_girdi.toPlainText()
        satirlar = ham_metin.split('\n')
        self.tabloyu_doldur(satirlar)

    def excelden_yukle(self):
        dosya_yolu, _ = QFileDialog.getOpenFileName(self, "Excel Dosyası Seç", "", "Excel Dosyaları (*.xlsx *.xls)")
        if dosya_yolu:
            try:
                # Sadece ilk sütunu okur (Referansların A sütununda olduğunu varsayıyoruz)
                df = pd.read_excel(dosya_yolu, header=None) 
                veri_listesi = df.iloc[:, 0].dropna().astype(str).tolist()
                self.tabloyu_doldur(veri_listesi)
                QMessageBox.information(self, "Başarılı", f"{len(veri_listesi)} satır başarıyla yüklendi.")
            except Exception as e:
                QMessageBox.critical(self, "Hata", f"Dosya okunurken bir hata oluştu:\n{str(e)}")

    def panoya_kopyala(self):
        panoya_gidecek_metin = "Orijinal Veri\tReferans Adedi\tAçılmış Referanslar\tUyarı\n"
        for row in range(self.tablo.rowCount()):
            orijinal = self.tablo.item(row, 0).text()
            adet = self.tablo.item(row, 1).text()
            acilmis = self.tablo.item(row, 2).text()
            uyari = self.tablo.item(row, 3).text()
            panoya_gidecek_metin += f"{orijinal}\t{adet}\t{acilmis}\t{uyari}\n"
            
        QApplication.clipboard().setText(panoya_gidecek_metin)
        QMessageBox.information(self, "Kopyalandı", "Veriler panoya kopyalandı! Excel'e yapıştırabilirsiniz.")

    def excel_kaydet(self):
        if self.tablo.rowCount() == 0:
            QMessageBox.warning(self, "Uyarı", "Kaydedilecek veri yok!")
            return
            
        dosya_yolu, _ = QFileDialog.getSaveFileName(self, "Excel Olarak Kaydet", "BOM_Temizlenmis.xlsx", "Excel Dosyaları (*.xlsx)")
        
        if dosya_yolu:
            veriler = []
            for row in range(self.tablo.rowCount()):
                veriler.append({
                    "Orijinal Veri": self.tablo.item(row, 0).text(),
                    "Referans Adedi": int(self.tablo.item(row, 1).text()),
                    "Açılmış Referanslar": self.tablo.item(row, 2).text(),
                    "Uyarı": self.tablo.item(row, 3).text()
                })
            
            df_kayit = pd.DataFrame(veriler)
            df_kayit.to_excel(dosya_yolu, index=False)
            QMessageBox.information(self, "Başarılı", "Dosya başarıyla kaydedildi!")

if __name__ == '__main__':
    app = QApplication(sys.argv)
    pencere = TopluBOMAraci()
    pencere.show()
    sys.exit(app.exec_())
