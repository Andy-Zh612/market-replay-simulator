from argparse import ArgumentParser
from pathlib import Path
import pandas as pd
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.gridspec import GridSpec
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.drawing.image import Image
import tkinter as tk
from tkinter import ttk
import warnings
import inspect

warnings.filterwarnings("ignore") # Отключаем все предупреждения

# === Инициализация основных переменных (констант) ===
parser = ArgumentParser(description="Replay a price series and produce an Excel trade journal.")
parser.add_argument("prices", nargs="?", type=Path, default=Path(__file__).parent / "examples" / "demo_prices.csv")
parser.add_argument("--batch", action="store_true", help="Write reports and exit without keeping the window open.")
args = parser.parse_args()
filename = str(args.prices)
report_name = args.prices.stem
kurs = [] # Список с тестовым курсом
order = [] # Список для формирование ордера. Включает в себя тикер инструмента, объём лота, направление сделки, точку входа в сделку. Допускается добавление дополнительных параметров
doh = 0.0 # Накопленный доход ($). Рассчитывается по формуле doh += p
p = 0.0 # Прибыль последней закрытой сделки ($). Рассчитывается по формуле p = v*lever*udp*(ky-kud)/kud-v*abs(udp)*lever*com
ptmin = 0.0 # Максимальная просадка в открытой сделке ($)
pt = 0.0 # Текущий доход в сделке ($). РАссчитывется по формуле pt = v*ud*lever*(ky-kud)/kud
kud = 0.0 # Цена входа в текущую сделку
ud = 0 # Текущая позиция: ud > 0 (long), ud < 0 (short); доля от депозита, задействованная в сделке 
udp = 0 # Предыдущая позиция (для определения смены позиции)
com = 0.0 # Комиссия (устанавливается пользователем)
lever = 1 # Финансовый рычаг (устанавливается пользователем)
v = 100.0 # Объём депозита ($) (устанавливается пользователем)
v_start = v # Стартовый объём депозита (равен начальному значению v). Используется для сравнения стартового значения капитала и текущего
s = 0 # Счётчик сделок (для журнала сделок)
zh = 2 # Счётчик строк для полного журнала (начинается с 2 из-за заголовка)
doh_trade = [] # График накопленного дохода
pt_trade = [] # График текущего дохода открытой позиции
ptmin_trade = [] # График максимальной просадки
ky_trade = [] # График тестового курса
fast_ma_trade = []  # График быстрой скользящей средней
slow_ma_trade = []  # График медленной скользящей средней
# === Инициализация основных переменных (констант) ===

# === Функция для получения курса в список ===
def get_ky(filename): # Поддерживаемые разрешения: .csv, .xlsx
    if filename.endswith('.csv'):
        return pd.read_csv(filename).values.flatten().tolist()
    elif filename.endswith('.xlsx'):
        return pd.read_excel(filename).values.flatten().tolist()
    else:
        raise ValueError("Неподдерживаемый формат файла")
# === Функция для получения курса в список ===

kurs = [float(x) for x in get_ky(filename)] # Формируем список из значений float тестового курса

# === Инициализация торгового алгоритма ===
def trading_algorithm(ky):
    global ud, udp
    
    # Инициализация переменных при первом вызове
    # Используем атрибуты функции для сохранения состояния между вызовами
    if not hasattr(trading_algorithm, 'initialized'):
        trading_algorithm.initialized = True
        trading_algorithm.price_history = []  # История цен для расчета скользящих средних
        trading_algorithm.fast_ma = 0.0       # Быстрая скользящая средняя
        trading_algorithm.slow_ma = 0.0       # Медленная скользящая средняя
        
        # Параметры стратегии (можно изменять)
        trading_algorithm.fast_period = 10    # Период быстрой скользящей средней (короткий)
        trading_algorithm.slow_period = 30    # Период медленной скользящей средней (длинный)
    
    # Сохраняем значения в атрибутах функции
    price_history = trading_algorithm.price_history
    fast_period = trading_algorithm.fast_period
    slow_period = trading_algorithm.slow_period
    
    # Алгоритм торговли
    
    # 1. ДОБАВЛЯЕМ ТЕКУЩУЮ ЦЕНУ В ИСТОРИЮ
    price_history.append(ky)
    
    # 2. ПРОВЕРЯЕМ, ХВАТАЕТ ЛИ ДАННЫХ ДЛЯ РАСЧЕТА
    # Нужно накопить достаточно данных для медленной скользящей средней
    if len(price_history) < slow_period:
        ud = 0  # Недостаточно данных - остаемся вне рынка
        return ud, udp
    
    # 3. РАСЧЕТ СКОЛЬЗЯЩИХ СРЕДНИХ
    # Быстрая MA: среднее за короткий период (последние fast_period цен)
    fast_ma = sum(price_history[-fast_period:]) / fast_period
    
    # Медленная MA: среднее за длинный период (последние slow_period цен)
    slow_ma = sum(price_history[-slow_period:]) / slow_period
    
    # 4. ТОРГОВЫЕ СИГНАЛЫ НА ОСНОВЕ ПЕРЕСЕЧЕНИЯ СКОЛЬЗЯЩИХ СРЕДНИХ
    # Сигнал ПОКУПКИ (LONG): быстрая MA пересекает медленную MA СНИЗУ ВВЕРХ
    # Это означает, что краткосрочный тренд становится сильнее долгосрочного
    if fast_ma > slow_ma:
        ud = 1.0  # Открываем LONG позицию
    
    # Сигнал ПРОДАЖИ (SHORT): быстрая MA пересекает медленную MA СВЕРХУ ВНИЗ  
    # Это означает, что краткосрочный тренд ослабевает
    elif fast_ma < slow_ma:
        ud = -1.0  # Открываем SHORT позицию
    
    # 5. СОХРАНЯЕМ РАСЧЕТНЫЕ ЗНАЧЕНИЯ ДЛЯ СЛЕДУЮЩЕГО ВЫЗОВА
    trading_algorithm.fast_ma = fast_ma
    trading_algorithm.slow_ma = slow_ma
    trading_algorithm.price_history = price_history
    
    return ud, udp

# === Проверка, пуста ли функция trading_algorithm ===
def is_tc_empty():
    source = inspect.getsource(trading_algorithm)
    return source.strip() == "def trading_algorithm(ky):\n    # Код пользователя\n    return ud, udp"
# === Проверка, пуста ли функция trading_algorithm ===
# === Инициализация торгового алгоритма ===

# === Система отчетности (Excel) ===
# Структура таблицы "Журнал": Начало
journal = Workbook() # Создание книги Excel для ведения журналов
wj = journal.active # Получение активного листа в книге
wj.title = "Полный журнал" # Название листа в книги
# Заголовки столбиков для полного журнала (описана каждая свеча)
wj['A1'] = 'Свеча' # Текущая обрабатываемая свеча (i)
wj['B1'] = 'Сделка' # Номер сделки (s)
wj['C1'] = 'Позиция' # Текущая позиция (udp*v*lever)
wj['D1'] = 'Вход' # Цена входа в текущую сделку (kud)
wj['E1'] = 'Текущий курс' # Текущая цена актива (ky)
wj['F1'] = 'Накопленный доход' # Накопленный доход (doh)
wj['G1'] = 'Текущий доход в сделке' # Текущий доход в сделке (pt)
wj['H1'] = 'Максимальная просадка' # Максимальная просадка, достигнутая за время торговли (ptmin)
wj.freeze_panes = 'A2' # Закрепление шапки таблицы при прокрутке

# Создание листа для записи только завершенных сделок
ws = journal.create_sheet("Сделки")
# Заголовки столбиков для журнала сделок
ws['A1'] = 'Свеча' # Свеча, на которой сделка закрылась (i)
ws['B1'] = 'Сделка' # Номер сделки (s)
ws['C1'] = 'Позиция' # Позиция, которая была закрыта (udp*v*lever)
ws['D1'] = 'Вход' # Цена входа в сделку (kud)
ws['E1'] = 'Выход' # Цена выхода из сделки (ky)
ws['F1'] = 'Накопленный доход' # Накопленный доход на момент закрытия сделки (doh)
ws['G1'] = 'Максимальная просадка' # Максимальная просадка, достигнутая за время торговли (ptmin)
ws['H1'] = 'Доступные средства' # Значение v с учётом результатов сделок
ws.freeze_panes = 'A2' # Закрепление шапки таблицы при прокрутке

# Другие листы на усмотрение пользователя

# Создаём цвета для ячеек Журнала: Начало
# 1. Ярко-зелёный
vibrant_green = PatternFill(start_color="4CAF50", end_color="4CAF50", fill_type="solid")
# 2. Ярко-красный
vibrant_red = PatternFill(start_color="FF3333", end_color="FF3333", fill_type="solid")
# Создаём цвета для ячеек Журнала: Конец
# Структура таблицы "Журнал": Конец
# === Система отчетности (Excel) ===

# === Пользовательский интерфейс (GUI) ===
# Создаем главное окно Tkinter
root = tk.Tk()
root.title("Market Replay Simulator")
if args.batch:
    root.withdraw()
root.geometry("1400x800")

# Создаем вкладки
tab_control = ttk.Notebook(root)
main_tab = ttk.Frame(tab_control)  # Главная вкладка
order_tab = ttk.Frame(tab_control)  # Вкладка со списком ордеров
tab_control.add(main_tab, text=f'Инструмент {report_name}')
tab_control.add(order_tab, text=f'Ордера')
# Другие вкладки на усмотрение пользователя
tab_control.pack(expand=1, fill='both')

# --- Настройка главной вкладки ---
fig = plt.figure(figsize=(14, 7))

# Сетка 2x2 с оптимальными пропорциями для Главной вкладки
gs = GridSpec(2, 2, figure=fig, width_ratios=[3, 1], height_ratios=[3, 1])

# Распределяем области
ax1 = fig.add_subplot(gs[0, 0])  # Левый верхний - график тестового курса
ax2 = fig.add_subplot(gs[1, 0])  # Левый середина - таблица текущей сделки
ax3 = fig.add_subplot(gs[:, 1])  # Правая часть - таблица статистики

# --- Настройка графика тестового курса (левый верхний) ---
line1, = ax1.plot([], [], linestyle='-', color='black', label=filename)

ax1.legend(loc='upper right') # Легенда закреплена в правом верхнем углу
ax1.grid(True) # Сетка включена
ax1.set_xlabel('Свечи') # Подпись оси Х
ax1.set_ylabel('$') # Подпись оси Y
if not is_tc_empty():
    ax1.set_title(f'{report_name}. Используется торговый алгоритм trading_algorithm') # Подпись окна с графиком
else:
    ax1.set_title(f'{report_name}') # Подпись окна с графиком
ax1.set_xlim(0, len(kurs)) # Предел значений по оси Х
ax1.set_ylim(min(kurs), max(kurs)) # Предел значений по оси Y
# --- Настройка графика тестового курса (левый верхний) ---

# --- Настройка таблицы сделки (середина слева) ---
ax2.axis('off') # Оси ХY отключены

# Формирование данных для таблицы в виде списка списков
deal_data = [
    ['Номер\nсделки', 'Цена\nвхода', 'Напраление\nсделки', 'Размер\nлота', 'Текущий\nдоход'],
    ['0', '0.0 $', '-', '0.0 $', '0.0 $']
]

# Создание таблицы
deal = ax2.table(
    cellText=deal_data, # Подключение данных для таблицы
    loc='center', # Положение таблицы
    cellLoc='left', # Выравнивание текста в ячейках
    bbox=[0, 0.0, 1, 0.6]  # Pазмер таблицы
)

deal.auto_set_font_size(False) # Автопотбор размера текста отключён
deal.set_fontsize(10) # Размер текста  
deal.scale(1, 1.3) # Масштаб
# --- Настройка таблицы сделки (середина слева) ---

# --- Настройка таблицы статистики (правая часть) ---
ax3.axis('off') # Оси ХY отключены

# Формирование данных для таблицы в виде списка списков
table_data = [
    ['Параметр', 'Значение'],
    ['Свечей\nобработано', '0'],
    ['Текущий\nкурс', '0.00 $'],
    ['Накопленный\nдоход', '0.00 $'],
    ['Максимальная\nпросадка', '0.00 $'],
    ['Финансовый\nрычаг', 'x1'],
    ['Комиссия', '0.00%'],
    ['Доступные\nсредства', '0.0 $']
]

# Создание таблицы
table = ax3.table(
    cellText=table_data, # Подключение данных для таблицы
    loc='center', # Положение таблицы
    cellLoc='left', # Выравнивание текста в ячейках
    bbox=[0.05, 0.15, 0.9, 0.85]  # Pазмер таблицы
)

table.auto_set_font_size(False) # Автопотбор размера текста отключён
table.set_fontsize(10) # Размер текста
table.scale(1, 1.3) # Масштаб
# --- Настройка таблицы статистики (правая часть) ---

# Настройка отступов для оптимального использования пространства в main_tab
fig.subplots_adjust(
    left=0.05,    # отступ слева
    right=1,      # отступ справа
    bottom=0.10,  # отступ снизу
    top=0.92,     # отступ сверху
    wspace=0.01,  # расстояние между колонками
    hspace=0.0    # расстояние между строками
)

# Сanvas для отображения данных на main_tab
canvas = FigureCanvasTkAgg(fig, main_tab)
canvas.get_tk_widget().pack(fill='both', expand=True, padx=5, pady=5)

# --- Добавление кнопки Buy и Sell под таблицей справа ---
# === Функции обработчики кнопок ===
def on_buy_button_click():
    if not is_tc_empty():
        return  # если tc не пустая — кнопка не работает
    global ud
    if ud != 1:
        ud += 1

def on_sell_button_click():
    if not is_tc_empty():
        return  # если tc не пустая — кнопка не работает
    global ud
    if ud != -1:
        ud -= 1
# === Функции обработчики кнопок ===

# Кнопка Buy
buy_button = tk.Button(
    main_tab, # Вкладка
    text="BUY", # Текст кнопки
    command=on_buy_button_click, # Действие при нажатии
    width=10, # Ширина
    height=2, # Высота
    bg="green", # Фон кнопки
    fg="white", # Фон текста
    font=('Arial', 12, 'bold') # Параметры шрифта текста
)

# Кнопка Sell 
sell_button = tk.Button(
    main_tab, # Вкладка
    text="SELL", # Текст кнопки
    command=on_sell_button_click, # Действие при нажатии
    width=10, # Ширина
    height=2, # Высота
    bg="red", # Фон кнопки
    fg="white", # Фон текста
    font=('Arial', 12, 'bold') # Параметры шрифта текста
)

# Размещение кнопки под таблицей справа с помощью place() по координатам
# Добавление кнопки Buy и Sell под таблицей справа 
buy_button.place(x=1100, y=640) # Кнопка Buy
sell_button.place(x=1250, y=640) # Кнопка Sell

# Блокировка кнопок, если функция trading_algorithm не пустая
if not is_tc_empty():
    buy_button.config(state=tk.DISABLED, bg='gray')
    sell_button.config(state=tk.DISABLED, bg='gray')
# --- Настройка главной вкладки ---

# --- Настройка вкладки ордеров ---
# Создание фрейма для списка ордеров
order_frame = ttk.Frame(order_tab)
order_frame.pack(fill='both', expand=True, padx=10, pady=10)

# Заголовок
order_label = ttk.Label(order_frame, text="Список ордеров:", font=('Times New Roman', 16, 'bold'))
order_label.pack(anchor='w', pady=(0, 10))

# Создание списка ордеров с прокруткой
order_list_frame = ttk.Frame(order_frame)
order_list_frame.pack(fill='both', expand=True)

# Создание Scrollbar
scrollbar = ttk.Scrollbar(order_list_frame)
scrollbar.pack(side='right', fill='y')

# Создание Listbox
order_list = tk.Listbox(
    order_list_frame, # Родительский контейнер, где будет размещен список
    yscrollcommand=scrollbar.set, # Cвязь со скроллбаром для вертикальной прокрутки
    font=('Times New Roman', 18, 'bold'), # Настройки шрифта
    bg='white', # Фон
    relief='flat', # Плоский стиль границы (без 3D-эффекта)
    activestyle='none'  # Удаление подчеркивания
)
order_list.pack(side='left', fill='both', expand=True) # Размещение виджета

# Настройка связи скроллбара с листбоксом
scrollbar.config(command=order_list.yview)

# Стилизация для лучшего отображения
style = ttk.Style()
style.configure("OrderList.TFrame", background="white")
# --- Настройка вкладки ордеров ---
# === Пользовательский интерфейс (GUI) ===

# === Главный цикл обработки данных (эмуция поступления новых свечей) ===
for i in range(len(kurs)):
    ky = kurs[i] # Курс/цена на данный момент времени

    ud, udp = trading_algorithm(ky)
    
    # Заполнение журнала: Начало
    if kud > 0: pt=v*udp*lever*(ky-kud)/kud # Текущий доход в сделке, если она открыта
    if pt < ptmin: ptmin = pt # Проверка, не максимальная ли это просадка

    # --- Запись в журнал сделок (только при закрытии сделки) ---
    if udp != ud and kud != 0 and udp != 0: # Лот изменился => открыта новая сделка 
        s += 1 # Увеличиваем счетчик сделок
        p = v*lever*udp*(ky-kud)/kud-v*abs(udp)*lever*com # Считаем результат закрытой сделки
        doh += p # Подсчёт накопленного дохода
        v += p # Корректировка депозита с учётом результата закрытой сделки
        ws.cell(row=s+1, column=1).value=i # Номер свечи
        ws.cell(row=s+1, column=2).value=s # Номер текущей сделки
        ws.cell(row=s+1, column=3).value=f'{(udp*v*lever):.2f} $' # Позиция 
        ws.cell(row=s+1, column=4).value=f'{kud} $' # Цена входа
        ws.cell(row=s+1, column=5).value=f'{ky} $' # Цена выхода (текущая цена)
        ws.cell(row=s+1, column=6).value=f'{doh:.2f} $' # Накопленный доход после закрытия
        ws.cell(row=s+1, column=7).value=f'{ptmin:.2f} $' # Макс. просадка
        ws.cell(row=s+1, column=8).value=f'{v:.2f} $' # Значение v с учётом результатов сделок

        if doh > 0: ws.cell(row=s+1, column=6).fill = vibrant_green # Если накопленный доход положительный, то зелёная ячейка
        else: ws.cell(row=s+1, column=6).fill = vibrant_red # Иначе красная ячейка
        if v > v_start: ws.cell(row=s+1, column=8).fill = vibrant_green # Если текущее значение депозита больше начального, то зелёная ячейка
        else: ws.cell(row=s+1, column=8).fill = vibrant_red # Иначе красная ячейка
    # --- Запись в журнал сделок (только при закрытии сделки) ---

    # --- Запись в полный журнал (каждую свечу) ---
    wj.cell(row=zh, column=1).value=i # Свеча
    wj.cell(row=zh, column=2).value=s # Количество совершённых сделок
    wj.cell(row=zh, column=3).value=f'{(udp*v*lever):.2f} $' # Текущая позиция
    wj.cell(row=zh, column=4).value=f'{kud} $' # Цена входа
    wj.cell(row=zh, column=5).value=f'{ky} $' # Текущая цена
    wj.cell(row=zh, column=6).value=f'{doh:.2f} $' # Накопленный доход
    wj.cell(row=zh, column=7).value=f'{pt:.2f} $' # Текущий доход в сделке ($)
    wj.cell(row=zh, column=8).value=f'{ptmin:.2f} $' # Макс. просадка

    if doh > 0: wj.cell(row=zh, column=6).fill = vibrant_green
    else: wj.cell(row=zh, column=6).fill = vibrant_red
    if pt > 0: wj.cell(row=zh, column=7).fill = vibrant_green
    else: wj.cell(row=zh, column=7).fill = vibrant_red
    
    zh += 1 # Увеличиваем счетчик строк полного журнала
    # --- Запись в полный журнал (каждую свечу) ---

    # Сбор данных для графиков: Начало
    doh_trade.append(doh) # График накопленного дохода
    pt_trade.append(pt) # График текущего дохода в сделке
    ptmin_trade.append(ptmin) # График максимальной просадки
    ky_trade.append(ky) # График тестового курса

    # Добавляем данные скользящих средних для графика
    if hasattr(trading_algorithm, 'fast_ma'):
        fast_ma_trade.append(trading_algorithm.fast_ma)
        slow_ma_trade.append(trading_algorithm.slow_ma)
    # Сбор данных для графиков: Конец
    # Заполнение журнала: Конец

    # --- Формирование ордера ---
    if udp != ud: # Тип активной сделки изменился => открыта новая сделка
        order = [] # Отчищаем ордер
        kud = ky # Устанавливаем точку входа по новому ордеру
        order.append(report_name) # "Тикер" инструмента
        order.append(abs(ud*v*lever)) # Объём сделки
        # Тип сделки
        if ud > 0 or ud == 0 and udp < 0:
            order.append('long')
        elif ud < 0 or ud == 0 and udp > 0:
            order.append('short')
        order.append(kud) # Точка входа
    # --- Формирование ордера ---

    # --- Добавляем новый ордер в Listbox и выводим на экран ---
    if udp != ud:
        order_text = f"Свеча {i}: Исполнен ордер по инструменту {order[0]} на сумму {abs(order[1]):.2f} $. Тип: {order[2]}, цена входа {order[3]} $" # Текстовое оповещение об исполненном ордере
        order_list.insert(tk.END, order_text) # Добовляем ордер в Listbox
        # order_list.see(tk.END)  # Автопрокрутка к новому элементу
        order_list.update_idletasks()  # Обновление интерфейса
    # --- Добавляем новый ордер в Listbox и выводим на экран ---

    # Обновление данных на Главной вкладке: Начало
    # --- Обновление графика курса ---    
    ky_count = [x for x in range(len(ky_trade))] # Заполнение списка для оси Х (количество обработанных свечей на данный момент)
    line1.set_data(ky_count, ky_trade) # Обновление данных для графика курса

    # Добавляем линии скользящих средних
    if fast_ma_trade and len(fast_ma_trade) == len(ky_count) and i > trading_algorithm.slow_period:
        if not hasattr(ax1, 'line_fast_ma'):
            # Создаем линии если их еще нет
            ax1.line_fast_ma, = ax1.plot([], [], linestyle='-', color='blue', 
                                        label=f'Fast MA ({trading_algorithm.fast_period})', alpha=0.7)
            ax1.line_slow_ma, = ax1.plot([], [], linestyle='-', color='red', 
                                        label=f'Slow MA ({trading_algorithm.slow_period})', alpha=0.7)
            ax1.legend(loc='upper right')  # Обновляем легенду

        # Обновляем данные линий
        ax1.line_fast_ma.set_data(ky_count, fast_ma_trade)
        ax1.line_slow_ma.set_data(ky_count, slow_ma_trade)

    # Подпись значения курса
    hlinee_ky = ax1.axhline(y=ky_trade[-1], color='black', linestyle='--', alpha=0.7, linewidth=1)
    lable_ky = ax1.text(0.02, ky_trade[-1], ky, 
             verticalalignment='center', horizontalalignment='left',
             color='black', fontsize=10, backgroundcolor='white',
             bbox=dict(boxstyle="round,pad=0.3", facecolor='white', alpha=0.8))
    
    # Подпись значения точки входа
    hlinee_kud = ax1.axhline(y=kud, color='purple', linestyle='--', alpha=0.7, linewidth=1)
    lable_kud = ax1.text(0.02, kud, kud, 
             verticalalignment='center', horizontalalignment='left',
             color='purple', fontsize=10, backgroundcolor='white',
             bbox=dict(boxstyle="round,pad=0.3", facecolor='white', alpha=0.8))

    # Автомасштабирование графика курса: Начало
    if ky_count:  # Если данные по оси Х
        ax1.set_xlim(min(ky_count), max(ky_count))  # Автомасштабирование по X
        
        # Автомасштабирование по Y для всех данных
        if ky_trade:  # Если есть данные по оси Y
            y_min = min(ky_trade)
            y_max = max(ky_trade)
            margin = (y_max - y_min) * 0.1  # 10% запас
            ax1.set_ylim(y_min - margin, y_max + margin)
    # Автомасштабирование графика курса: Конец
    # --- Обновление графика курса ---

    # --- Обновление таблицы статистики ---
    if doh_trade and ky_trade and pt_trade:
        table._cells[(1, 1)].get_text().set_text(str(i))  # Свечей обработано 
        table._cells[(2, 1)].get_text().set_text(f'{ky} $')  # Текущий курс 
        table._cells[(3, 1)].get_text().set_text(f'{doh:.2f} $')  # Накопленный доход 
        table._cells[(4, 1)].get_text().set_text(f'{ptmin:.2f} $')  # Максимальная просадка
        table._cells[(5, 1)].get_text().set_text(f'x{lever}')  # Финансовый рычаг
        table._cells[(6, 1)].get_text().set_text(f'{com}%')  # Комиссия 
        table._cells[(7, 1)].get_text().set_text(f'{v:.2f} $')  # Значение v с учётом результатов сделок

        if doh > 0:
            table._cells[(3, 1)].set_facecolor('#4CAF50')  # зеленый
        else:
            table._cells[(3, 1)].set_facecolor("#D72929")  # красный
        if v > v_start:
            table._cells[(7, 1)].set_facecolor('#4CAF50')  # зеленый
        else:
            table._cells[(7, 1)].set_facecolor("#D72929")  # красный
    # --- Обновление таблицы статистики ---

    # --- Обновление таблицы сделки ---
    deal._cells[(1, 0)].get_text().set_text(str(s))
    deal._cells[(1, 1)].get_text().set_text(f'{kud} $')
    if ud > 0:
        deal._cells[(1, 2)].get_text().set_text('long')
    elif ud < 0:
        deal._cells[(1, 2)].get_text().set_text('short')
    else:
        deal._cells[(1, 2)].get_text().set_text('-')
    deal._cells[(1, 3)].get_text().set_text(f'{(ud*v*lever):.2f} $')
    deal._cells[(1, 4)].get_text().set_text(f'{pt:.2f} $')

    if pt > 0:
        deal._cells[(1, 4)].set_facecolor('#4CAF50')  # зеленый
    else:
        deal._cells[(1, 4)].set_facecolor("#D72929")  # красный
    if ud*v*lever > 0:
        deal._cells[(1, 3)].set_facecolor('#4CAF50')  # зеленый
    else:
        deal._cells[(1, 3)].set_facecolor("#D72929")  # красный
    # --- Обновление таблицы сделки ---
    # Обновление данных на Главной вкладке: Конец

    udp = ud # Продолжение текущей сделки

    canvas.draw()
    root.update()
    lable_ky.remove() # Удаление подписи значения курса, чтобы метки не накапливались на графике
    hlinee_ky.remove() # Удаление горизонтальной линии курса, чтобы метки не накапливались на графике
    lable_kud.remove() # Удаление подписи значения точки входа, чтобы метки не накапливались на графике
    hlinee_kud.remove() # Удаление горизонтальной линии точки входа, чтобы метки не накапливались на графике
# === Главный цикл обработки данных (эмуция поступления новых свечей) ===

# === Построение итоговых графиков для записи в журнал ===
# График тестового курса: Начало
count = [x for x in range(len(ky_trade))] # Ось х

plt.figure(figsize=(10, 5))
plt.plot(count, ky_trade, linestyle='-', color='black', label=report_name)
plt.title(f'Тестовый курс {report_name}', fontsize=14) # Заголовок
plt.xlabel('Свечи', fontsize=12) # Подпись оси X
plt.ylabel('$', fontsize=12) # Подпись оси Y
plt.grid(True, linestyle='--', alpha=0.7) # Создание сетки; alpha=0.7 - прозрачность сетки
plt.legend() # Легенда
plt.savefig( # Сохрание изображения графика для последующей вставки в полный журнал
    f'Тестовый курс {report_name}_Test2.png',
    dpi=300,              
    bbox_inches='tight', # Обрезать пустые поля  
)

# Загрузка изображения
img = Image(f'Тестовый курс {report_name}_Test2.png')

# Уменьшение размеров изображения
img.width = 700 # Ширина в пикселях
img.height = 450  # Высота в пикселях

# Вставка изображения в ячейку J2 на листе "Полный журнал"
wj.add_image(img, "J2")
# График тестового курса: Конец

# График дохода и просадок: Начало
count = [x for x in range(len(doh_trade))] # Ось х
plt.figure(figsize=(10, 5))
plt.plot(count, doh_trade, linestyle='-', color='blue', label=f'Доход: {doh:.2f} $')
plt.plot(count, pt_trade, linestyle='-', color='green', label='Доход по сделкам ($)')
plt.plot(count, ptmin_trade, linestyle='-', color='red', label=f'Максимальная просадка: {ptmin:.2f} $')
plt.hlines(y=0, xmin=count[0], xmax=count[-1], color='black', linestyle='-') # 0
plt.title('Доход', fontsize=14) # Заголовок
plt.xlabel('Свечи', fontsize=12) # Подпись оси X
plt.ylabel('$', fontsize=12) # Подпись оси Y
plt.grid(True, linestyle='--', alpha=0.7) # Создание сетки; alpha=0.7 - прозрачность сетки
plt.legend() # Легенда
plt.savefig( # Сохрание изображения графика для последующей вставки в полный журнал
    f'Доход и просадки {report_name}_Test2.png',
    dpi=300,              
    bbox_inches='tight', # Обрезать пустые поля  
)

# Загрузка изображения
img = Image(f"Доход и просадки {report_name}_Test2.png")

# Уменьшение размеров изображения
img.width = 700 # Ширина в пикселях
img.height = 450  # Высота в пикселях

# Вставка изображения в ячейку J2 на листе "Сделки"
ws.add_image(img, "J2")
# График дохода и просадок: Конец

# Другие графики на усмотрение пользователя
# === Построение итоговых графиков для записи в журнал ===

# === Финальное форматирование файла Excel ===
border_style = Border(left=Side(style='thin'),
                     right=Side(style='thin'),
                     top=Side(style='thin'),
                     bottom=Side(style='thin'))

# Применение форматирования ко всем ячейкам во всех листах
for sheet in [wj, ws]:
    for row in sheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border_style
    # Автоподбор ширины столбцов для каждого листа
    for col in sheet.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = (max_length + 2)
        sheet.column_dimensions[column].width = adjusted_width
# === Финальное форматирование файла Excel ===

journal.save(f'Журнал {report_name}_Test2.xlsx') # Сохранение файла журнала на диск

if args.batch:
    root.destroy()
else:
    root.mainloop()
