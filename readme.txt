Скрипт автоматизации: сверка данных МИС (mis.egisznso.ru) и Excel.
Логика: если врач из Excel найден среди подписантов на сайте -> «+», иначе «-».

LOGIN    = ""    # <-- вставьте логин
PASSWORD = ""   # <-- вставьте пароль

SITE_URL     = "https://mis.egisznso.ru/"
EXCEL_FILE   = "Врачи СЭМД 2026.xlsx"
ORGANIZATION = "НОККД"

SEARCH_TIMEOUT     = 360
PAGINATION_TIMEOUT = 360

HEADER_ROW = 3
NAME_COL   = 1

Установка: pip install selenium openpyxl