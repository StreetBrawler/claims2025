import sys
from PyQt5.QtCore import *
from PyQt5.QtWidgets import *
from PyQt5.QtGui import *
import claims
import time

class FSapp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("INFO")
        self.showFullScreen()

        try:
            value = str(claims.claimsengine(boo='app_data/screen_boo', moo='app_data/screen_moo', mzo='app_data/screen_mzo'))
        except:
            value = 'Загрузка...'

        font_light = QFont("Helvetica Neue", 100)
        font_bold = QFont("Helvetica Neue", 100)
        font_light.setWeight(QFont.Light)
        font_bold.setWeight(QFont.Bold)
        #font.setBold(True)
        
        self.layout = QVBoxLayout()
        self.layout.setAlignment(Qt.AlignCenter)
        self.label_11 = QLabel("Подано заявлений")
        self.label_11.setFont(font_light)
        self.label_11.setAlignment(Qt.AlignCenter)
        self.label_12 = QLabel(value)
        self.label_12.setFont(font_bold)
        self.label_12.setAlignment(Qt.AlignCenter)

        self.layout.addWidget(self.label_11)
        self.layout.addWidget(self.label_12)

        self.setLayout(self.layout)

        # поверх окон
        #self.setWindowFlags(Qt.WindowStaysOnTopHint | Qt.FramelessWindowHint)

        screens = QGuiApplication.screens()

        # на втором, если нет, то на первом
        if len(screens) >= 2:
            screen = screens[1]
        else:
            screen = screens[0]
        geometry = screen.geometry()
        self.setGeometry(geometry)
        self.showFullScreen()

        self.timer = QTimer(self)
        self.timer.timeout.connect(self.update_value)
        self.timer.start(300000) #1000 = 1s.
    
    def update_value(self):
        claims.download('https://abit.s-vfu.ru/screen#filial=1&form=1&level=1', 'app_data/screen_boo')
        time.sleep(5)
        claims.download('https://abit.s-vfu.ru/screen#filial=1&form=1&level=3', 'app_data/screen_moo')
        time.sleep(5)
        claims.download('https://abit.s-vfu.ru/screen#filial=1&form=2&level=3', 'app_data/screen_mzo')
        value = str(claims.claimsengine(boo='app_data/screen_boo', moo='app_data/screen_moo', mzo='app_data/screen_mzo'))
        self.label_12.setText(value)
    
    def keyPressEvent(self, event):
            if event.key() == Qt.Key_Escape:
                QApplication.quit()




def main():
    app = QApplication(sys.argv)

    window = FSapp()
    window.show()

    app.exec()
    sys.exit(app.exec_())

if __name__=="__main__":
    main()
