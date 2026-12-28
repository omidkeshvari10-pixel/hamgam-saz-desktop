# -*- coding: utf-8 -*-
import os, sys
from pathlib import Path
from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtWidgets import QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton, QFileDialog, QMessageBox, QProgressBar
import mdp_core

class Job(QThread):
    finished_ok = Signal(dict)
    failed = Signal(str)
    progress = Signal(int)
    def __init__(self, his, mdp, output):
        super().__init__(); self.his=his; self.mdp=mdp; self.output=output
    def run(self):
        try:
            self.progress.emit(15)
            his, invalid = mdp_core.load_his(self.his)
            self.progress.emit(45)
            mdp = mdp_core.load_mdp(self.mdp)
            self.progress.emit(70)
            result = mdp_core.write_report(his, mdp, self.output, invalid)
            self.progress.emit(100); self.finished_ok.emit(result)
        except Exception as e: self.failed.emit(str(e))

class Window(QMainWindow):
    def __init__(self):
        super().__init__(); self.setWindowTitle("همگام ساز OK"); self.resize(900,620)
        root=QWidget(); root.setLayoutDirection(Qt.RightToLeft); self.setCentralWidget(root)
        lay=QVBoxLayout(root); lay.setContentsMargins(30,25,30,25); lay.setSpacing(15)
        title=QLabel("همگام ساز OK"); title.setStyleSheet("font-size:26px;font-weight:bold;color:#17365D")
        lay.addWidget(title)
        sub=QLabel("تطبیق مستقیم فایل HIS با اطلاعات رسمی MDP بر اساس کد ژنریک پنج‌رقمی")
        lay.addWidget(sub)
        self.his=QLineEdit(); self.mdp=QLineEdit(); self.out=QLineEdit(str(Path.home()/"Desktop"/"گزارش_همگام_ساز_OK.xlsx"))
        self.add_picker(lay,"فایل استخراج‌شده از HIS",self.his,False)
        self.add_picker(lay,"فایل رسمی MDP",self.mdp,False)
        self.add_picker(lay,"مسیر ذخیره گزارش",self.out,True)
        rules=QLabel("زرد: تعهد بیشتر از قیمت فروش   |   قرمز: تعهد کمتر   |   سبز: برابر\nگروه خاص فقط برای ردیف قرمز، برابر ۳ برابر قیمت MDP بدون یارانه محاسبه می‌شود.")
        rules.setWordWrap(True); rules.setStyleSheet("background:#eef3f8;padding:15px;border-radius:8px")
        lay.addWidget(rules)
        row=QHBoxLayout(); self.run=QPushButton("ساخت گزارش نهایی"); self.run.clicked.connect(self.start_job)
        portal=QPushButton("ورود به سامانه MDP"); portal.clicked.connect(lambda: __import__("webbrowser").open("https://mdp.ihio.gov.ir"))
        row.addWidget(portal); row.addStretch(); row.addWidget(self.run); lay.addLayout(row)
        self.status=QLabel("آماده شروع"); lay.addWidget(self.status)
        self.bar=QProgressBar(); lay.addWidget(self.bar); lay.addStretch()
        foot=QLabel("برنامه‌نویسی و طراحی توسط دکتر امید کشوری شریف"); foot.setStyleSheet("color:#7b8794")
        lay.addWidget(foot)
        self.setStyleSheet("QMainWindow{background:#f5f7fa} QLineEdit{padding:9px;background:white;border:1px solid #ccd5df;border-radius:6px} QPushButton{padding:11px 18px;background:#167d70;color:white;border:0;border-radius:7px;font-weight:bold} QPushButton:hover{background:#11675c}")
    def add_picker(self,layout,label,edit,save):
        layout.addWidget(QLabel(label)); row=QHBoxLayout(); edit.setReadOnly(True); row.addWidget(edit)
        b=QPushButton("انتخاب مسیر" if save else "انتخاب فایل")
        b.clicked.connect(lambda: self.pick(edit,save)); row.addWidget(b); layout.addLayout(row)
    def pick(self,edit,save):
        if save: p,_=QFileDialog.getSaveFileName(self,"ذخیره گزارش",edit.text(),"Excel (*.xlsx)")
        else: p,_=QFileDialog.getOpenFileName(self,"انتخاب فایل اکسل","","Excel (*.xlsx *.xls *.xlsm)")
        if p: edit.setText(p)
    def start_job(self):
        h,m,o=self.his.text().strip(),self.mdp.text().strip(),self.out.text().strip()
        if not h or not m or not o or not os.path.isfile(h) or not os.path.isfile(m):
            QMessageBox.warning(self,"اطلاعات ناقص","فایل HIS، فایل MDP و مسیر ذخیره گزارش را بررسی کنید."); return
        self.run.setEnabled(False); self.job=Job(h,m,o); self.job.progress.connect(self.bar.setValue)
        self.job.finished_ok.connect(self.done); self.job.failed.connect(self.error); self.job.start()
        self.status.setText("در حال پردازش...")
    def done(self,r):
        self.run.setEnabled(True); self.status.setText("گزارش با موفقیت ساخته شد.")
        QMessageBox.information(self,"گزارش آماده شد",f"ردیف‌های خروجی: {r['matched']}\nزرد: {r['yellow']} | قرمز: {r['red']} | سبز: {r['green']}\nبدون تطبیق: {r['unmatched']}\n\n{self.out.text()}")
    def error(self,e):
        self.run.setEnabled(True); self.status.setText("خطا در پردازش")
        QMessageBox.critical(self,"خطا",e)

if __name__=="__main__":
    app=QApplication(sys.argv); app.setLayoutDirection(Qt.RightToLeft); w=Window(); w.show(); sys.exit(app.exec())
