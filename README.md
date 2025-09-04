LBMA Tool

Скрипты:
    [python -m venv venv]
    [venv/Scripts/activate]

    python main.py parse
    python main.py calc

    pyinstaller --onefile --name lbma_tool main.py 
    # build exe

Требуемые библиотеки:
    pandas, playwright, xlsxwriter, pyinstaller

Особенности и допущения:
    - Данные берутся с сайта LBMA
    - Цены - только PM значения, если они есть
    - Для exe нужен установленный pyinstaller

# Выполнено:
    - Все основные задания (кроме запуска через ехе, осталось подкрутить к нему playwright driver)
    - Логгирование в файл (дополнительное)