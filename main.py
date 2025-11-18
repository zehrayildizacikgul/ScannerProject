"""
HP USB Tarayıcı - MVC Design Pattern
Kullanım: python main.py
"""

import os
import sys
from datetime import datetime
from abc import ABC, abstractmethod

try:
    import win32com.client
except ImportError:
    print("Kurulum: pip install pywin32")
    sys.exit(1)


# ============= MODEL =============

class ScannerModel:
    """Tarayıcı iş mantığı - sadece tarama işlemlerini yönetir"""

    def __init__(self):
        self.device = None
        self.wia = None

    def connect(self):
        """USB tarayıcıya bağlan"""
        try:
            self.wia = win32com.client.Dispatch("WIA.DeviceManager")

            for i in range(1, self.wia.DeviceInfos.Count + 1):
                dev_info = self.wia.DeviceInfos.Item(i)
                if dev_info.Type == 1:  # Scanner
                    self.device = dev_info.Connect()
                    device_name = dev_info.Properties('Name').Value
                    return True, device_name

            return False, "Tarayıcı bulunamadı"

        except Exception as e:
            return False, str(e)

    def scan(self, output_path):
        """Tarama yap ve belirtilen yola kaydet"""
        if not self.device:
            raise Exception("Cihaz bağlı değil")

        try:
            item = self.device.Items(1)
            image = item.Transfer()
            image.SaveFile(output_path)
            return True

        except Exception as e:
            raise Exception(f"Tarama hatası: {e}")

    def is_connected(self):
        """Bağlantı durumunu kontrol et"""
        return self.device is not None


# ============= VIEW (Arayüz Katmanı) =============

class View(ABC):
    """Soyut arayüz sınıfı - farklı arayüzler için temel"""

    @abstractmethod
    def show_message(self, message, msg_type="info"):
        """Mesaj göster"""
        pass

    @abstractmethod
    def show_connection_status(self, connected, device_name=None):
        """Bağlantı durumunu göster"""
        pass

    @abstractmethod
    def show_scan_result(self, success, file_path=None, error=None):
        """Tarama sonucunu göster"""
        pass

    @abstractmethod
    def get_user_input(self):
        """Kullanıcı girişi al"""
        pass


class ConsoleView(View):
    """Terminal/Konsol arayüzü"""

    def __init__(self):
        self.colors = {
            'success': '\033[92m',
            'error': '\033[91m',
            'info': '\033[94m',
            'warning': '\033[93m',
            'end': '\033[0m'
        }

    def _colorize(self, text, color_type):
        """Renkli metin (Windows CMD destekliyorsa)"""
        if sys.platform == "win32":
            return text
        return f"{self.colors.get(color_type, '')}{text}{self.colors['end']}"

    def show_header(self):
        """Başlık göster"""
        print("=" * 60)
        print("HP USB TARAYICI")
        print("=" * 60)
        print()

    def show_message(self, message, msg_type="info"):
        """Mesaj göster"""
        symbol = {
            'success': '✓',
            'error': '❌',
            'info': 'ℹ',
            'warning': '⚠'
        }.get(msg_type, '')

        print(self._colorize(f"{symbol} {message}", msg_type))

    def show_connection_status(self, connected, device_name=None):
        """Bağlantı durumunu göster"""
        if connected:
            self.show_message(f"Bağlandı: {device_name}", "success")
        else:
            self.show_message(f"Bağlantı başarısız: {device_name}", "error")
            self.show_message("Kontrol: USB takılı mı? Yazıcı açık mı?", "warning")

    def show_scan_result(self, success, file_path=None, error=None):
        """Tarama sonucunu göster"""
        if success:
            self.show_message(f"Kaydedildi: {file_path}", "success")
        else:
            self.show_message(f"Tarama hatası: {error}", "error")

    def get_user_input(self):
        print("\nBelgeyi yerleştir ve ENTER'a bas (çıkmak için 'q'): ", end='')
        return input().strip().lower()

    def show_instructions(self):
        """Kullanım talimatları"""
        print("Kullanım:")
        print("  • ENTER → Tarama yap")
        print("  • q     → Çıkış")
        print()


# ============= CONTROLLER =============

class ScannerController:
    """Model ve View arasındaki koordinasyon"""

    def __init__(self, model, view, storage_path="taramalar"):
        self.model = model
        self.view = view
        self.storage_path = storage_path
        self._ensure_storage_directory()

    def _ensure_storage_directory(self):
        """Kayıt dizinini oluştur"""
        if not os.path.exists(self.storage_path):
            os.makedirs(self.storage_path)

    def _generate_filename(self):
        """Dosya adı oluştur"""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"tarama_{timestamp}.jpg"
        return os.path.join(self.storage_path, filename)

    def connect_scanner(self):
        """Tarayıcıya bağlan"""
        self.view.show_message("USB tarayıcı aranıyor...", "info")
        success, result = self.model.connect()

        if success:
            self.view.show_connection_status(True, result)
        else:
            self.view.show_connection_status(False, result)

        return success

    def perform_scan(self):
        """Tarama işlemini yönet"""
        if not self.model.is_connected():
            self.view.show_message("Tarayıcı bağlı değil!", "error")
            return False

        try:
            self.view.show_message("Tarama başlıyor...", "info")

            file_path = self._generate_filename()
            self.model.scan(file_path)

            self.view.show_scan_result(True, file_path)
            return True

        except Exception as e:
            self.view.show_scan_result(False, error=str(e))
            return False

    def run(self):
        """Ana uygulama döngüsü"""
        self.view.show_header()

        # Bağlantı kur
        if not self.connect_scanner():
            return

        self.view.show_instructions()

        #Ana döngü
        while True:
            user_input = self.view.get_user_input()

            if user_input == 'q':
                self.view.show_message("Güle güle!", "info")
                break

            # ENTER basıldı - tara
            self.perform_scan()


# ============= FACTORY =============

class ScannerApplicationFactory:
    """Uygulama bileşenlerini oluşturur"""

    @staticmethod
    def create_application(view_type="console"):
        """Uygulama nesnelerini oluştur ve yapılandır"""

        # Model oluştur
        model = ScannerModel()

        # View oluştur
        if view_type == "console":
            view = ConsoleView()
        else:
            raise ValueError(f"Desteklenmeyen view tipi: {view_type}")

        # Controller oluştur
        controller = ScannerController(model, view)

        return controller


# ============= MAIN =============

def main():
    """Uygulama başlangıç noktası"""
    try:
        # Factory ile uygulama oluştur
        app = ScannerApplicationFactory.create_application("console")

        # Uygulamayı çalıştır
        app.run()

    except KeyboardInterrupt:
        print("\n\nProgram sonlandırıldı.")
    except Exception as e:
        print(f"Beklenmeyen hata: {e}")


if __name__ == "__main__":
    main()
