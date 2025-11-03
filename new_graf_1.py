import sys
import threading
import time
import random
from datetime import datetime
from io import BytesIO
import psycopg2
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QPushButton, QVBoxLayout, QWidget,
    QFileDialog, QMessageBox, QLabel, QSizePolicy, QHBoxLayout, QGridLayout
)
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QTimer, QBuffer, QByteArray
import pyqtgraph as pg
from PyQt5 import QtGui
from pyqtgraph.exporters import ImageExporter
from docx import Document
import openpyxl
from openpyxl import load_workbook
from PIL import Image
import io
import tempfile
import numpy as np
from pymodbus.client.serial import ModbusSerialClient as ModbusClient
# --- Работа с БД ---


def get_db_connection():
    try:
        return psycopg2.connect(
            user='postgres', password='postgres',
            host='localhost', port='5432', database='mydb'
        )
    except Exception as e:
        print(f"Ошибка подключения: {e}")
        return None

def init_db():
    conn = get_db_connection()
    if conn:
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute("""
                    CREATE TABLE IF NOT EXISTS data_points2 (
                        id SERIAL PRIMARY KEY,
                        time TIMESTAMP,
                        value FLOAT,
                        value2 FLOAT
                    )
                """)
                cursor.close()
                conn.commit()
        except Exception as e:
            print(f"Ошибка инициализации базы данных: {e}")
        finally:
            conn.close()

def insert_random_value(value, value2):
    conn = get_db_connection()
    if conn:
        try:
            with conn:
                cursor = conn.cursor()
                cursor.execute(
                    "INSERT INTO data_points2 (time, value, value2) VALUES (%s, %s, %s)",
                    (datetime.now(), value, value2)
                )
                cursor.close()
                conn.commit()
        except Exception as e:
            print(f"Ошибка вставки данных: {e}")
        finally:
            conn.close()

def get_all_values():
    conn = get_db_connection()
    if conn:
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT time, value, value2 FROM data_points2 ORDER BY time")
            data = cursor.fetchall()
            cursor.close()
            return data
        except Exception as e:
            print(f"Ошибка получения данных: {e}")
            return []
        finally:
            conn.close()
    return []


# Класс для потока генерации чисел
class NumberGeneratorThread(QThread):
    new_number = pyqtSignal(int, int)  # индекс окна, число
    def __init__(self, index):
        super().__init__()
        self.index = index
        self.running = True

    def run(self):
        while self.running:
            num = random.randint(0, 10000)
            self.new_number.emit(self.index, num)
            time.sleep(random.uniform(0.5, 2))

    def stop(self):
        self.running = False

# --- Поток генерации данных ---

class InsertRandomDataThread(QThread):
    def __init__(self):
        super().__init__()
        self._stop_event = threading.Event()

    def run(self):
        while not self._stop_event.is_set():
            value = random.uniform(0, 10)
            value2 = random.uniform(0, 10)
            insert_random_value(value, value2)
            self.msleep(1000)

    def stop(self):
        self._stop_event.set()


class NumbersWindow(QWidget):
    closed = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Числовые окна")
        self.setFixedSize(1500, 550)  # фиксированный размер окна
        self.labels = []
        self.threads = []

        self.standard_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: none;"
        self.active_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: green;"
        self.inactive_style = "border: 2px solid black; font-size: 40px; font-family: Arial; background-color: red;"

        self.pressure_labels = [
            "РАМПА",
            "ВХОДНОЕ Р",
            "ЗАДАННОЕ Р",
            "ВЫХОДНОЕ Р",
            "Доп. давление 5",
            "Доп. давление 6",
            "Доп. давление 7",
            "Доп. давление 8"
        ]

        self.init_ui()
        # Настройка Modbus клиента
        self.client = ModbusClient(
            method='rtu',
            port='COM6',  # Укажите свой порт
            baudrate=115200,
            parity='N',
            bytesize=8,
            timeout=1
        )
        self.client.connect()

        # Таймер для опроса
        self.poll_timer = QTimer()
        self.poll_timer.timeout.connect(self.poll_modbus)
        self.poll_timer.start(1000)  # каждые 1 секунда

        # Начальное выделение первого числа
        self.update_number(0, 0)

        self.start_threads()

    def set_active_number(self, index):
        for i, label in enumerate(self.labels):
            if i == index:
                label.setStyleSheet(self.active_style)
            else:
                label.setStyleSheet(self.standard_style)

    def init_ui(self):
        # Главный вертикальный layout
        main_layout = QVBoxLayout()

        # Верхний горизонтальный layout для кнопки справа
        top_layout = QHBoxLayout()
        self.btn_close = QPushButton("Закрыть")
        self.btn_close.setFixedSize(60, 50)
        self.btn_close.setStyleSheet("background-color: red; color: white; font-weight: bold;")
        self.btn_close.clicked.connect(self.close_and_notify)
        top_layout.addStretch()
        top_layout.addWidget(self.btn_close)

        main_layout.addLayout(top_layout)

        # Layout для чисел
        numbers_layout = QHBoxLayout()

        # Создаем 8 меток
        for i in range(8):
            v_layout = QVBoxLayout()

            # Название
            label_title = QLabel(self.pressure_labels[i])
            label_title.setFixedSize(150, 50)  # ширина и высота для читаемости
            label_title.setAlignment(Qt.AlignCenter)
            label_title.setStyleSheet("font-size: 16px; font-weight: bold;")

            # Значение
            label_value = QLabel("0")
            label_value.setMinimumSize(60, 60)
            label_value.setFixedSize(150, 80)
            label_value.setAlignment(Qt.AlignCenter)
            label_value.setStyleSheet("border: 2px solid black; font-size: 40px; font-family: Arial;")
            label_value.setStyleSheet(self.standard_style)

            v_layout.addWidget(label_title)
            v_layout.addWidget(label_value)

            self.labels.append(label_value)
            # Вставляем вертикальный блок в горизонтальный layout
            numbers_layout.addLayout(v_layout)

        main_layout.addLayout(numbers_layout)

        self.setLayout(main_layout)

    def start_threads(self):
        # Запуск потоков
        for i in range(3, 8):
            thread = NumberGeneratorThread(i)
            thread.new_number.connect(self.update_number)
            self.threads.append(thread)
            thread.start()

    def update_number(self, index, value):
        # Обновление значения в QLabel
        label = self.labels[index]
        label.setText(str(value))
        if index < 4:
            # Активный
            label.setStyleSheet(self.active_style)
            # выделяем только активный
            for i in range(4):
                if i != index:
                    self.labels[i].setStyleSheet(self.inactive_style)
        else:
            # остальные постоянные красные
            label.setStyleSheet(self.inactive_style)

    def poll_modbus(self):
        # Адреса регистров
        addresses = [0, 1, 2, 3]
        for i, addr in enumerate(addresses):
            try:
                result = self.client.read_holding_registers(addr, 1, slave=1)
                if not result.isError():
                    value = result.registers[0]
                else:
                    value = 0
            except:
                value = 0
            # Обновление значения и выделение активного
            self.update_number(i, value)


    def close_and_notify(self, event):
        # Перед закрытием эмитируем сигнал
        self.closed.emit()
        # Остановим потоки и вызовем родительский обработчик
        for thread in getattr(self, 'threads', []):
            thread.stop()
        for thread in getattr(self, 'threads', []):
            thread.wait()
        super().close()


# --- Главное окно ---

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Программа анализа данных и визуализации")
        self.resize(1000, 700)
        self.debug_mode = False
        init_db()
        self.imported_time = []
        self.imported_value = []

        self.numbers_window = None  # переменная для окна

        self.widget = QWidget()
        self.layout = QVBoxLayout()

        self.time_label = QLabel("Текущее время: --:--:--")
        self.layout.addWidget(self.time_label)

        # Графики
        self.top_plot = pg.PlotWidget(title="График данных")
        self.bottom_plot = pg.PlotWidget(title="Обзор данных")
        self.top_plot.setBackground((230, 230, 230))
        self.bottom_plot.setBackground((230, 230, 230))
        self.layout.addWidget(self.top_plot)
        self.layout.addWidget(self.bottom_plot)

        self.btn_clear_table = QPushButton("Очистить таблицу базы данных")
        self.layout.insertWidget(0, self.btn_clear_table)  # вставляем в верхнюю часть макета

        # Кнопки управления
        self.btn_open_numbers = QPushButton("Открыть числа")
        self.pushButton_naladki = QPushButton("Режим наладки")
        self.layout.addWidget(self.pushButton_naladki)
        self.pushButton_naladki.clicked.connect(self.toggle_debug_mode)
        self.btn_start_stop = QPushButton("Start/Stop Вставки данных")
        self.btn_export_graph = QPushButton("Экспорт графика в Word")
        self.btn_export_excel = QPushButton("Экспорт данных в Excel")
        self.btn_import_excel = QPushButton("Импортировать из Excel")
        self.layout.addWidget(self.btn_import_excel)
        self.btn_import_excel.clicked.connect(self.import_data_from_excel)
        self.btn_exit = QPushButton("Выход")



        # self.btn_toggle_line = QPushButton("Скрыть линию", self)
        # self.btn_toggle_line.clicked.connect(self.toggle_bottom_line)

        # 2. Для хранения состояния видимости линии
        self.layout.insertWidget(1, self.btn_open_numbers)  # разместите там, где удобно
        self.btn_open_numbers.clicked.connect(self.open_numbers_window)
        self.bottom_line_visible = True
        self.bottom_line = self.bottom_plot.plot([], [], pen='r', symbol='o', symbolPen='r', symbolBrush='r', name='Второе значение')
        self.btn_clear_top = QPushButton("Очистить верхний")
        self.btn_clear_bottom = QPushButton("Очистить нижний")
        self.btn_clear_both = QPushButton("Очистить оба")
        self.layout.addWidget(self.btn_start_stop)
        self.layout.addWidget(self.btn_export_graph)
        self.layout.addWidget(self.btn_export_excel)
        self.layout.addWidget(self.btn_exit)

        # Для очистки графиков
        self.layout.addWidget(self.btn_clear_top)
        self.layout.addWidget(self.btn_clear_bottom)
        self.layout.addWidget(self.btn_clear_both)

        self.widget.setLayout(self.layout)
        self.setCentralWidget(self.widget)

        # Связи
        self.btn_start_stop.clicked.connect(self.toggle_insertion)
        self.btn_export_graph.clicked.connect(self.export_graph_to_word)
        self.btn_export_excel.clicked.connect(self.export_data_to_excel)
        self.btn_exit.clicked.connect(self.close)
        self.btn_clear_top.clicked.connect(self.clear_top_graph)
        self.btn_clear_bottom.clicked.connect(self.clear_bottom_graph)
        self.btn_clear_both.clicked.connect(self.clear_both_graph)


        self.btn_clear_table.clicked.connect(self.clear_data_points2_table)


        # Поток вставки данных
        self.insert_thread = None

        # Таймер для обновления UI
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_ui)
        self.timer.start(1000)

        self.update_ui()

    def clear_top_graph(self):
        self.top_plot.clear()
        self.top_plot.setBackground('w')

    def clear_bottom_graph(self):
        self.bottom_plot.clear()
        self.bottom_plot.setBackground('w')

    # def toggle_bottom_line(self):
    #     """Переключение видимости линии на bottom_plot и смена текста кнопки."""
    #     line = getattr(self, 'bottom_line', None)
    #     if line:
    #         self.bottom_line_visible = not self.bottom_line_visible
    #         line.setVisible(self.bottom_line_visible)
    #         # Можно также изменить цвет, если нужно выделение цветом
    #         if self.bottom_line_visible:
    #             line.setPen('b')  # вернуть синий цвет
    #             self.btn_toggle_line.setText("Скрыть линию")
    #         else:
    #             line.setPen(None)  # скрыть линию (или установить прозрачной)
    #             self.btn_toggle_line.setText("Показать линию")

    def clear_data_points2_table(self):
        import psycopg2  # убедитесь, что импорт есть
        try:
            conn = psycopg2.connect(
                user='postgres',
                password='postgres',
                host='localhost',
                port='5432',
                database='mydb'
            )
            cursor = conn.cursor()
            cursor.execute('TRUNCATE TABLE ONLY data_points2 RESTART IDENTITY')
            conn.commit()
            cursor.close()
            conn.close()
            print("Таблица data_points2 очищена.")
        except Exception as e:
            print(f"Ошибка при очистке таблицы: {e}")

    def open_numbers_window(self):
        if self.numbers_window is None or not self.numbers_window.isVisible():
            self.block_insertion()
            self.numbers_window = NumbersWindow()
            # Подключение сигнала закрытия
            self.numbers_window.closed.connect(self.restore_after_numbers_window)
            self.numbers_window.show()

    def restore_after_numbers_window(self):
        # Восстанавливаем интерфейс и вставки
        self.unblock_insertion()

    def on_numbers_window_closed(self):
        # Разблокируем интерфейс и вставку
        self.unblock_insertion()

    def block_insertion(self):
        """Останавливает поток вставки, если он запущен, и блокирует интерфейс."""
        if hasattr(self, 'insert_thread') and self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
            self.insert_thread = None
            self.btn_start_stop.setText("Start/Stop Вставки данных")
        self.setEnabled(False)  # блокируем весь интерфейс

    def unblock_insertion(self):
        """Разблокирует интерфейс и запускает вставку, если она должна быть активна."""
        self.setEnabled(True)
        # По желанию, можно автоматически запускать вставку:
        # self.toggle_insertion()

    def plot_data(self, times, values, graph):
        """
        Отображает данные на указанном графике.
        times: список времени (timestamp)
        values: список значений
        graph: объект графика (pyqtgraph PlotItem)
        """
        try:
            graph.clear()
            if len(times) > 0 and len(values) > 0:
                # Можно преобразовать times в массив для построения
                x = np.array(times)
                y = np.array(values)
                graph.plot(x, y, pen='b')
                # Настроить оси, если нужно
                # Например, для отображения времени
        except Exception as e:
            print(f"Ошибка при отображении данных: {e}")

    def plot_bottom_data(self, times, values, values2, graph):
        """
        Отображает данные на указанном графике.
        times: список времени (timestamp)
        values: список значений
        graph: объект графика (pyqtgraph PlotItem)
        """
        try:
            graph.clear()

            # Проверка типа и содержимого
            if not isinstance(times, (list, np.ndarray)):
                print(f"Ошибка: 'times' должно быть списком или ndarray, получено {type(times)}")
                return
            if len(times) == 0:
                print("Массив 'times' пуст.")
                return

            if len(values) > 0 and len(values2) > 0:
                x = np.array(times)
                y = np.array(values)
                y2 = np.array(values2)
                graph.plot(x, y, pen='b')
                graph.plot(x, y2, pen='r')
        except Exception as e:
            print(f"Ошибка при отображении данных: {e}")

    def clear_both_graph(self):
        self.top_plot.clear()
        self.bottom_plot.clear()
        self.top_plot.setBackground('w')
        self.bottom_plot.setBackground('w')

    def toggle_insertion(self):
        if self.insert_thread and self.insert_thread.isRunning():
            # Остановка существующего потока вставки данных
            self.insert_thread.stop()
            self.insert_thread.wait()
            self.insert_thread = None
            self.btn_start_stop.setText("Start/Stop Вставки данных")
        else:
            # Запуск нового потока вставки данных
            self.insert_thread = InsertRandomDataThread()
            self.insert_thread.start()
            self.btn_start_stop.setText("Остановить вставку")

    def toggle_debug_mode(self):
        self.debug_mode = not self.debug_mode
        mode_text = "Режим наладки" if self.debug_mode else "Обычный режим"
        self.pushButton_naladki.setText(mode_text)
        print(f"Текущий режим: {mode_text}")

        # Обновление графиков в режиме наладке
        self.clear_top_graph()
        self.clear_bottom_graph()
        if hasattr(self, 'imported_time') and hasattr(self, 'imported_value') and hasattr(self, 'imported_value2'):
            self.plot_data(self.imported_time, self.imported_value, self.top_plot)
            self.plot_data(self.imported_time, self.imported_value, self.bottom_plot)

    def update_ui(self):
        # Обновление времени
        current_time = datetime.now().strftime("%H:%M:%S")
        self.time_label.setText(f"Текущее время: {current_time}")

        data = get_all_values()
        if not data:
            return

        # разделение данных
        data_all = data
        data_top = data[-100:] if len(data) >= 100 else data

        # массив времени и значений для графиков
        times_all = [dt[0] for dt in data_all]
        values_all = [dt[1] for dt in data_all]
        values2_all = [dt[2] for dt in data_all]

        timestamps_all = [dt.timestamp() for dt in times_all]

        times_top = [dt[0] for dt in data_top]
        values_top = [dt[1] for dt in data_top]
        timestamps_top = [dt.timestamp() for dt in times_top]

        # очищаем графики
        self.top_plot.clear()
        #self.bottom_plot.clear()

        # строим основной график
        if timestamps_top:
            self.top_plot.plot(timestamps_top, values_top, pen='r', symbol='o', symbolPen='r', symbolBrush='r')
        if timestamps_all:
            self.bottom_plot.plot(timestamps_all, values_all, pen='b', symbol='o', symbolPen='b', symbolBrush='b')

        try:
            # подготовка данных
            times_line = [dt[0].timestamp() if hasattr(dt[0], 'timestamp') else dt[0] for dt in data]
            second_vals = [dt[2] for dt in data]

            # обновляем линию без пересоздания графика
            if hasattr(self, 'bottom_line'):
                self.bottom_line.setData(times_line, second_vals)
            else:
                self.bottom_line = self.bottom_plot.plot(times_line, second_vals, pen='r', symbol='o', symbolPen='r', symbolBrush='r', name='Второе значение')

        except Exception as e:
            print(f"Ошибка при обновлении второй линии: {e}")

            # установка меток и слэков оси

        def timestamp_to_str(ts):
            return datetime.fromtimestamp(ts).strftime("%H:%M:%S")

        for plot, timestamps in zip([self.top_plot, self.bottom_plot], [timestamps_top, timestamps_all]):
            axis = plot.getAxis('bottom')
            if len(timestamps) > 1:
                step = max(1, len(timestamps) // 10)
                ticks = [
                    (ts, timestamp_to_str(ts))
                    for ts in timestamps[::step]
                ]
                axis.setTicks([ticks])
            plot.setLabel('left', 'Значения')
            plot.setLabel('bottom', 'Время')


    def export_graph_to_word(self):
        filename, _ = QFileDialog.getSaveFileName(self, "Сохранить файл Word", "", "Word Files (*.docx)")
        if not filename:
            return
        try:
            # Захватываем изображение графика
            pixmap = self.bottom_plot.grab()

            # Создаем QBuffer для получения байтов
            buffer = QBuffer()
            buffer.open(QBuffer.ReadWrite)
            pixmap.save(buffer, 'PNG')
            byte_array = buffer.data()

            # Временный файл для вставки
            import os
            with tempfile.NamedTemporaryFile(delete=False, suffix='.png') as tmp_file:
                tmp_path = tmp_file.name
                # Записываем изображение во временный файл
                tmp_file.write(byte_array)

            # Создаем документ Word
            doc = Document()

            # Получаем размеры изображения через PIL
            from PIL import Image
            with Image.open(tmp_path) as img:
                img_width, img_height = img.size  # в пикселях

            # Размеры страницы A4 в пунктах (1 дюйм = 72 пункта)
            page_width_pt = 595
            page_height_pt = 842
            margin_pt = 72  # 1 дюйм

            max_width_pt = page_width_pt - 2 * margin_pt
            max_height_pt = page_height_pt - 2 * margin_pt

            # Рассчитываем масштаб
            img_aspect = img_width / img_height
            page_aspect = max_width_pt / max_height_pt

            if img_width > max_width_pt or img_height > max_height_pt:
                if img_aspect > page_aspect:
                    scale_ratio = max_width_pt / img_width
                else:
                    scale_ratio = max_height_pt / img_height
            else:
                scale_ratio = 1

            # Рассчитываем размеры в пунктах
            display_width_pt = int(img_width * scale_ratio)
            display_height_pt = int(img_height * scale_ratio)

            # Обратите внимание: в add_picture лучше передавать параметры в единицах,
            # поддерживаемых `python-docx` (Points, Inches и т.д.)
            # Тут используют Inches, так как ширина/высота в пунктах, а 1 дюйм=72 пункта
            from docx.shared import Inches, Pt

            # Переводим в Inches
            def pts_to_inches(pt):
                return pt / 72

            width_in = pts_to_inches(display_width_pt)
            height_in = pts_to_inches(display_height_pt)

            # Вставляем изображение
            doc.add_picture(tmp_path, width=Inches(width_in), height=Inches(height_in))

            # Сохраняем документ
            doc.save(filename)

            # Удаляем временный файл
            os.remove(tmp_path)

            QMessageBox.information(self, "Успех", "График успешно экспортирован в Word.")

        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Произошла ошибка при экспорте: {e}")

    def export_data_to_excel(self):
        """
        Экспорт данных в Excel (текущие все)
        """
        try:
            filename, _ = QFileDialog.getSaveFileName(self, "Сохранить данные в Excel", "", "Excel Files (*.xlsx)")
            if filename:
                wb = openpyxl.Workbook()
                ws = wb.active
                ws.title = "Данные"
                ws.append(["Время", "Значение 1", "Значение 2"])

                data = get_all_values()  # Эту функцию реализуйте для получения всех данных
                for row in data:
                    ws.append([row[0].strftime("%Y-%m-%d %H:%M:%S"), row[1], row[2]])

                wb.save(filename)
                QMessageBox.information(self, "Успех", "Данные успешно экспортированы в Excel.")
        except Exception as e:
            QMessageBox.warning(self, "Ошибка", f"Ошибка при экспорте: {e}")

    def import_data_from_excel(self):
        filename, _ = QFileDialog.getOpenFileName(
            self, "Выберите Excel-файл для импорта", "", "Excel Files (*.xlsx *.xls)"
        )
        if not filename:
            return

        try:
            # Открытие Excel файла
            wb = load_workbook(filename)
            sheet = wb.active

            parsed_times = []
            parsed_values = []
            parsed_values2 = []

            # Парсинг данных из Excel
            for row in sheet.iter_rows(min_row=3, values_only=True):
                time_cell, value_cell, value2_cell = row

                # Обработка времени
                if isinstance(time_cell, datetime):
                    dt = time_cell
                elif isinstance(time_cell, str):
                    try:
                        dt = datetime.strptime(time_cell, "%Y-%m-%d %H:%M:%S")
                    except ValueError:
                        continue  # пропускаем строки с некорректным форматом времени
                else:
                    continue  # пропускаем, если формат не распознан

                # Обработка значения
                try:
                    value = float(value_cell)
                    value2 = float(value2_cell)
                except (TypeError, ValueError):
                    continue  # пропускаем некорректные значения

                parsed_times.append(dt)
                parsed_values.append(value)
                parsed_values2.append(value2)

            # Конвертация времени в float (timestamp) для графика
            times_unix = [dt.timestamp() for dt in parsed_times]

            # Подключение к PostgreSQL
            conn = psycopg2.connect(
                user='postgres',
                password='postgres',
                host='localhost',
                port='5432',
                database='mydb'
            )
            cursor = conn.cursor()

            # Очистка таблицы
            cursor.execute("DELETE FROM data_points2")
            conn.commit()

            # Вставка новых данных
            data_to_insert = [(dt, v, c) for dt, v, c in zip(parsed_times, parsed_values, parsed_values2)]  # сохраняем как datetime
            insert_query = "INSERT INTO data_points2 (time, value, value2) VALUES (%s, %s, %s)"
            cursor.executemany(insert_query, data_to_insert)
            conn.commit()

            # Загрузка всех данных для отображения
            cursor.execute("SELECT time, value, value2 FROM data_points2 ORDER BY time")
            rows = cursor.fetchall()

            # Преобразование времени из базы (может быть datetime или строка)
            times = []
            for row in rows:
                time_obj = row[0]
                if isinstance(time_obj, datetime):
                    times.append(time_obj.timestamp())
                elif isinstance(time_obj, str):
                    try:
                        dt = datetime.strptime(time_obj, "%Y-%m-%d %H:%M:%S")
                        times.append(dt.timestamp())
                    except:
                        continue
                else:
                    continue

            values = [row[1] for row in rows]
            values2 = [row[2] for row in rows]
            cursor.close()
            conn.close()

            # Обновление графика
            self.clear_top_graph()
            self.clear_bottom_graph()

            # Передача данных в графики
            self.plot_data(times, values, self.top_plot)
            self.plot_bottom_data(times, values, value2, self.bottom_plot)

            QMessageBox.information(self, "Импорт завершен", "Данные успешно импортированы из Excel.")

        except Exception as e:
            QMessageBox.warning(self, "Ошибка импорта", f"Не удалось импортировать данные:\n{e}")

    def closeEvent(self, event):
        if self.insert_thread and self.insert_thread.isRunning():
            self.insert_thread.stop()
            self.insert_thread.wait()
        event.accept()

# --- запуск ---
if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec_())