from argparse import ArgumentParser
from pathlib import Path
from time import sleep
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
from math import sin, cos

warnings.filterwarnings("ignore") # Отключаем все предупреждения

# === Инициализация основных переменных (констант) ===
parser = ArgumentParser(description="Симулятор биржи: эксперимент с цифровым фильтром.")
parser.add_argument("prices", nargs="?", type=Path, default=Path(__file__).parent / "examples" / "demo_prices.csv")
parser.add_argument("--batch", action="store_true", help="Сохранить отчёт и завершить работу.")
parser.add_argument("--step-ms", type=int, default=0, help="Пауза между шагами в интерактивном режиме.")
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
cl_trade = [] # График основного фильтра cl
cl45_trade = [] # График фильтра cl45 (торговый сигнал)
clp_trade = [] # График предыдущего значения cl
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
    global ud, udp, cl, clp, clpp, cl45, kypp, trez, d1, d2, d3
    
    # Инициализация переменных при первом вызове
    # Используем атрибуты функции для сохранения состояния между вызовами
    if not hasattr(trading_algorithm, 'initialized'):
        trading_algorithm.initialized = True
        trading_algorithm.cl = 0.0        # Основной резонансный фильтр
        trading_algorithm.clp = 0.0       # Предыдущее значение cl (cl previous)
        trading_algorithm.clpp = 0.0      # Значение cl два шага назад (cl previous previous)
        trading_algorithm.cl45 = 0.0      # Фильтр с фазовым сдвигом 45° (торговый сигнал)
        trading_algorithm.kypp = 0.0      # Цена два шага назад (курс previous previous)
        trading_algorithm.trez = 500     # Резонансный период фильтра (количество свечей)
        trading_algorithm.d1 = 0.999999   # Коэффициент полосы пропускания (очень узкая полоса)
        
        # Расчет коэффициентов фильтра на основе периода и полосы пропускания
        # d2 - коэффициент для основного резонансного фильтра
        trading_algorithm.d2 = -(1 + trading_algorithm.d1) * cos(2 * 3.141592 / trading_algorithm.trez)
        # d3 - коэффициент для фазового фильтра (45° сдвиг)
        trading_algorithm.d3 = (-1) * (1 - sin(2 * 3.141592 / trading_algorithm.trez)) / cos(2 * 3.141592 / trading_algorithm.trez)
    
    # Сохраняем значения в атрибутах функции для сохранения состояния между вызовами
    cl = trading_algorithm.cl
    clp = trading_algorithm.clp
    clpp = trading_algorithm.clpp
    cl45 = trading_algorithm.cl45
    kypp = trading_algorithm.kypp
    trez = trading_algorithm.trez
    d1 = trading_algorithm.d1
    d2 = trading_algorithm.d2
    d3 = trading_algorithm.d3
    
    # Алгоритм торговли
    if kypp == 0:  # Первый вызов - инициализация нулевыми значениями
        cl, clp, clpp, cl45 = 0.0, 0.0, 0.0, 0.0
        ud = 0  # Начальная позиция - нет открытых сделок
    else:
        # ОБНОВЛЕНИЕ ФИЛЬТРОВ:
        # 1. Сохраняем предыдущие значения с округлением
        clpp = round(clp, 4)  # cl два шага назад
        clp = round(cl, 4)    # cl один шаг назад
        
        # 2. ОСНОВНОЙ РЕЗОНАНСНЫЙ ФИЛЬТР (второго порядка):
        # cl = -d2*clp - d1*clpp + 0.5*(1-d1)*(ky-kypp)
        # Это рекурсивный цифровой фильтр, выделяющий циклическую компоненту
        # с периодом ~7668 свечей. Очень узкая полоса пропускания (d1 близко к 1)
        # обеспечивает сильное сглаживание и выделение только долгосрочных трендов
        cl = round(-d2 * clp - d1 * clpp + 0.5 * (1 - d1) * (ky - kypp), 4)
        
        # 3. ФАЗОВЫЙ ФИЛЬТР (опережение на 45° относительно основного):
        # cl45 = -d3*cl45 + 0.5*(1-d3)*(cl-clp)
        # Этот фильтр создает опережение на 45° по фазе относительно cl
        # Используется для прогнозирования моментов смены тренда
        # Благодаря фазовому опережению, cl45 пересекает ноль РАНЬШЕ чем cl достигает экстремума
        clp45 = round(cl45, 6)  # Сохраняем предыдущее значение cl45
        cl45 = round(-d3 * cl45 + 0.5 * (1 - d3) * (cl - clp), 6)
        
        # ПРИНЯТИЕ ТОРГОВЫХ РЕШЕНИЙ:
        # Критерий основан на знаке cl45 (фильтр с фазовым сдвигом)
        # Когда cl45 пересекает ноль снизу вверх - сигнал к покупке
        # Когда cl45 пересекает ноль сверху вниз - сигнал к продаже
        if cl45 >= 0:
            ud = 1.0  # LONG позиция
        else:
            ud = -1.0 # SHORT позиция
    
    # Сохраняем текущие значения для следующего вызова
    # Это критически важно для рекурсивных фильтров - они зависят от предыдущих состояний
    trading_algorithm.cl = cl
    trading_algorithm.clp = clp
    trading_algorithm.clpp = clpp
    trading_algorithm.cl45 = cl45
    trading_algorithm.kypp = ky  # Сохраняем текущую цену как "предыдущую" для следующего шага
    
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
root.title("Симулятор биржи")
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
    bbox=[0.15, 0.15, 0.8, 0.85]  # Pазмер таблицы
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
buy_button.place(x=1110, y=640) # Кнопка Buy
sell_button.place(x=1270, y=640) # Кнопка Sell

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
for i in range(1, len(kurs)):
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

    if hasattr(trading_algorithm, 'cl'):
        cl_trade.append(trading_algorithm.cl)
        cl45_trade.append(trading_algorithm.cl45)
        clp_trade.append(trading_algorithm.clp)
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

    # Добавляем линии фильтров
    if cl_trade and len(cl_trade) == len(ky_count) and i > 10:  # Добавляем условие i>10 чтобы данные накопились
        # Создаем линии если их еще нет (первоначальная инициализация графиков)
        if not hasattr(ax1, 'line_cl'):
            # СОЗДАНИЕ ВТОРОЙ ОСИ Y ДЛЯ ФИЛЬТРОВ:
            # Фильтры cl и cl45 имеют значения в диапазоне ±0.0001, 
            # а цена курса - сотни, поэтому они не видны на одной оси
            # twinx() создает новую ось Y с независимым масштабом, но общей осью X
            ax1_filter = ax1.twinx()

            # СОЗДАНИЕ ЛИНИЙ ФИЛЬТРОВ:
            # line_cl - синяя линия основного резонансного фильтра
            ax1.line_cl, = ax1_filter.plot([], [], linestyle='-', color='blue', 
                                          label='CL фильтр', alpha=0.7, linewidth=1)
            # line_cl45 - красная линия фазового фильтра с опережением (прогнозные сигналы)
            ax1.line_cl45, = ax1_filter.plot([], [], linestyle='-', color='red', 
                                          label='CL45 опережающий', alpha=0.7, linewidth=1)

            ax1_filter.tick_params(axis='y', labelcolor='blue')       # Цвет меток правой оси

            # ОБЪЕДИНЕНИЕ ЛЕГЕНД:
            # Собираем линии и подписи с обеих осей в одну общую легенду
            lines1, labels1 = ax1.get_legend_handles_labels()  # С основной оси (цена)
            lines2, labels2 = ax1_filter.get_legend_handles_labels()  # С дополнительной оси (фильтры)
            ax1.legend(lines1 + lines2, labels1 + labels2, loc='upper right')  # Объединенная легенда

        # ОБНОВЛЕНИЕ ДАННЫХ ЛИНИЙ НА КАЖДОЙ СВЕЧЕ:
        # Подставляем актуальные данные в уже созданные линии
        ax1.line_cl.set_data(ky_count, cl_trade)      # Обновляем линию CL фильтра
        ax1.line_cl45.set_data(ky_count, cl45_trade)  # Обновляем линию CL45 сигнала

        # АВТОМАСШТАБИРОВАНИЕ ДЛЯ ФИЛЬТРОВ:
        # Динамически подстраиваем масштаб второй оси под текущие значения фильтров
        if cl_trade and cl45_trade:
            all_filter_data = cl_trade + cl45_trade  # Объединяем данные обоих фильтров
            y_min_filter = min(all_filter_data)      # Минимальное значение
            y_max_filter = max(all_filter_data)      # Максимальное значение
            margin_filter = (y_max_filter - y_min_filter) * 0.1  # 10% запас по краям
            # Устанавливаем новые пределы для оси Y фильтров
            ax1.line_cl.axes.set_ylim(y_min_filter - margin_filter, y_max_filter + margin_filter)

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
    if not args.batch and args.step_ms > 0:
        sleep(args.step_ms / 1000)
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
    f'Тестовый курс {report_name}_Test1.png',
    dpi=300,              
    bbox_inches='tight', # Обрезать пустые поля  
)

# Загрузка изображения
img = Image(f'Тестовый курс {report_name}_Test1.png')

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
    f'Доход и просадки {report_name}_Test1.png',
    dpi=300,              
    bbox_inches='tight', # Обрезать пустые поля  
)

# Загрузка изображения
img = Image(f"Доход и просадки {report_name}_Test1.png")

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

journal.save(f'Журнал {report_name}_Test1.xlsx') # Сохранение файла журнала на диск

if args.batch:
    root.destroy()
else:
    root.mainloop()
