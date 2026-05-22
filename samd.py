"""
Скрипт автоматизации: сверка данных МИС (mis.egisznso.ru) и Excel.
Логика: если врач из Excel найден среди подписантов на сайте -> «+», иначе «-».

Установка: pip install selenium openpyxl
"""

import re
import time
from datetime import date
from pathlib import Path

import openpyxl
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# ─────────────────────────────────────────────
# КОНСТАНТЫ
# ─────────────────────────────────────────────
LOGIN    = ""    # <-- вставьте логин
PASSWORD = ""   # <-- вставьте пароль

SITE_URL     = "https://mis.egisznso.ru/"
EXCEL_FILE   = "Врачи СЭМД 2026.xlsx"
ORGANIZATION = "НОККД"

SEARCH_TIMEOUT     = 360
PAGINATION_TIMEOUT = 360

HEADER_ROW = 3
NAME_COL   = 1

# ─────────────────────────────────────────────
# Утилиты
# ─────────────────────────────────────────────

def normalize(text: str) -> str:
    """Нижний регистр, один пробел."""
    return re.sub(r"\s+", " ", text.strip()).lower()

def make_short(full_name: str) -> str:
    """
    Полное ФИО с сайта -> короткий ключ для сравнения.
    «балабанов игорь александрович» -> «балабанов и.а.»
    «балабанов игорь»               -> «балабанов и.»
    """
    parts = normalize(full_name).split()
    if not parts:
        return ""
    # Фамилия + инициалы без пробелов: «балабанов и.а.»
    initials = "".join(p[0] + "." for p in parts[1:] if p)
    return parts[0] + (" " + initials if initials else "")

def make_key(excel_name: str) -> str:
    """
    ФИО из Excel -> ключ для сравнения.
    «Балабанов И.А.» -> «балабанов и.а.»
    «Самойлова А.В»  -> «самойлова а.в.»
    «Яхонтов Д.А»    -> «яхонтов д.а.»
    """
    s = normalize(excel_name)
    # Убираем пробелы вокруг точек: "и . а ." -> "и.а."
    s = re.sub(r"\s*\.\s*", ".", s)
    # Добавляем точку в конце если её нет
    if s and s[-1] != ".":
        s += "."
    return s

def get_current_month_col(ws) -> int:
    month_num = date.today().month
    ru_months = ["январь","февраль","март","апрель","май","июнь",
                 "июль","август","сентябрь","октябрь","ноябрь","декабрь"]
    ru_short  = ["янв","фев","мар","апр","май","июн",
                 "июл","авг","сен","окт","ноя","дек"]
    targets = {ru_months[month_num-1], ru_short[month_num-1],
               str(month_num), f"{month_num:02d}"}
    for cell in ws[HEADER_ROW]:
        if cell.value is None:
            continue
        val = str(cell.value).strip().lower()
        if val in targets:
            print(f"[Excel] Месяц найден: столбец {cell.column} (заголовок «{cell.value}»)")
            return cell.column
    fallback = month_num + 1
    print(f"[Excel] Заголовок не найден, используем столбец {fallback}")
    return fallback

def get_month_date_range() -> tuple:
    today = date.today()
    first = today.replace(day=1)
    return first.strftime("%d.%m.%Y"), today.strftime("%d.%m.%Y")

def js_click(driver, el):
    driver.execute_script("arguments[0].click();", el)

def js_set_value(driver, el, value: str):
    driver.execute_script("arguments[0].value = arguments[1];", el, value)
    driver.execute_script(
        "arguments[0].dispatchEvent(new Event('input',  {bubbles:true}));"
        "arguments[0].dispatchEvent(new Event('change', {bubbles:true}));",
        el
    )

def close_alert_or_modal(driver, timeout: int = 4) -> None:
    """Закрывает нативный alert или кастомное модальное окно с кнопкой OK."""
    # 1. Нативный alert
    try:
        WebDriverWait(driver, timeout).until(EC.alert_is_present())
        alert = driver.switch_to.alert
        print(f"[Браузер] Alert: «{alert.text[:80]}» → OK")
        alert.accept()
        return
    except Exception:
        pass

    # 2. Кастомное модальное окно — ищем любую кнопку OK/Закрыть/Понятно
    try:
        ok_btn = WebDriverWait(driver, timeout).until(
            EC.element_to_be_clickable((
                By.XPATH,
                "//*["
                "  contains(@class,'ctrl_button') or "
                "  self::button"
                "]"
                "[.//div[normalize-space(text())='ОК' or normalize-space(text())='OK' "
                "       or normalize-space(text())='Закрыть' or normalize-space(text())='Понятно'] "
                " or normalize-space(text())='ОК' or normalize-space(text())='OK' "
                " or normalize-space(text())='Закрыть']"
            ))
        )
        print(f"[Браузер] Modal: кнопка «{ok_btn.text.strip()}» → клик")
        js_click(driver, ok_btn)
    except Exception:
        pass


# ─────────────────────────────────────────────
# Excel
# ─────────────────────────────────────────────

def load_doctors_from_excel(path: str):
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    doctors = []
    for row in ws.iter_rows(min_row=HEADER_ROW + 1, min_col=NAME_COL, max_col=NAME_COL):
        cell = row[0]
        if cell.value:
            doctors.append((cell.row, str(cell.value).strip()))
    print(f"[Excel] Загружено врачей: {len(doctors)}")
    return wb, doctors

def update_excel(wb, path: str, doctors: list, found_set: set) -> None:
    """
    found_set — множество КОРОТКИХ ключей с сайта («балабанов и.а.»).
    doctors   — список (row, «Балабанов И.А.») из Excel.
    Сравниваем make_key(excel) с found_set.
    """
    ws = wb.active
    col = get_current_month_col(ws)
    plus_count = minus_count = 0

    print("\n[Сверка] Результаты:")
    for row_idx, name in doctors:
        key = make_key(name)
        if key in found_set:
            mark = "+"
            plus_count += 1
            print(f"  + {name}  (ключ: «{key}»)")
        else:
            mark = "-"
            minus_count += 1
            # Показываем похожие для диагностики
            similar = [s for s in found_set if s.split()[0] == key.split()[0]]
            if similar:
                print(f"  - {name}  (ключ: «{key}»)  похожие: {similar}")
            else:
                print(f"  - {name}  (ключ: «{key}»)")
        ws.cell(row=row_idx, column=col).value = mark

    wb.save(path)
    print(f"\n[Excel] Подписали: {plus_count}, не подписали: {minus_count}.")


# ─────────────────────────────────────────────
# Браузер
# ─────────────────────────────────────────────

def build_driver() -> webdriver.Chrome:
    opts = Options()
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-notifications")
    return webdriver.Chrome(options=opts)


def login(driver) -> None:
    print("[Браузер] Открываем сайт...")
    driver.get(SITE_URL)
    WebDriverWait(driver, 30).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "input[type='text']"))
    )
    driver.find_element(By.CSS_SELECTOR, "input[type='text']").send_keys(LOGIN)
    driver.find_element(By.CSS_SELECTOR, "input[type='password']").send_keys(PASSWORD)
    btn = WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "div[name='btnLogin']"))
    )
    js_click(driver, btn)
    print("[Браузер] Кнопка «Войти» нажата, ждём...")
    WebDriverWait(driver, 60).until(
        lambda d: (
            d.find_elements(By.CSS_SELECTOR, "div[name='Btn']") or
            d.find_elements(By.XPATH, "//div[contains(@class,'mmMainMenu')]")
        )
    )
    print("[Браузер] Вход выполнен.")


def select_organization_and_role(driver) -> None:
    if driver.find_elements(By.XPATH, "//div[contains(@class,'mmMainMenu')]"):
        print("[Браузер] Уже в главном меню.")
        return

    print("[Браузер] Выбираем организацию...")
    inputs = WebDriverWait(driver, 15).until(
        lambda d: d.find_elements(By.CSS_SELECTOR, "input[type='text']")
        if len(d.find_elements(By.CSS_SELECTOR, "input[type='text']")) >= 1 else False
    )
    org_input = inputs[0]
    org_input.click()
    time.sleep(0.3)
    org_input.send_keys(ORGANIZATION)
    time.sleep(2)
    try:
        org_item = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((
                By.XPATH,
                f"//*[contains(normalize-space(text()),'{ORGANIZATION}') and not(self::input)]"
            ))
        )
        js_click(driver, org_item)
        time.sleep(1)
    except Exception:
        print("[Браузер] Организация уже выбрана или не найдена в списке.")

    print("[Браузер] Выбираем роль «Главный врач»...")
    try:
        role_item = WebDriverWait(driver, 8).until(
            EC.element_to_be_clickable((
                By.XPATH,
                "//*[contains(normalize-space(text()),'Главный врач') and not(self::input)]"
            ))
        )
        js_click(driver, role_item)
        time.sleep(1)
    except Exception:
        print("[Браузер] Роль уже выбрана или не найдена.")

    print("[Браузер] Нажимаем «Выбор»...")
    btn_vybor = WebDriverWait(driver, 15).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "div[name='Btn']"))
    )
    driver.execute_script("arguments[0].scrollIntoView(true);", btn_vybor)
    time.sleep(0.3)
    js_click(driver, btn_vybor)

    WebDriverWait(driver, 30).until(
        EC.presence_of_element_located(
            (By.XPATH, "//div[contains(@class,'mmMainMenu')]")
        )
    )
    print("[Браузер] Главное меню загружено.")


def navigate_to_reports(driver) -> None:
    print("[Браузер] Открываем «Отчёты на подпись»...")
    menu_item = WebDriverWait(driver, 30).until(
        EC.element_to_be_clickable((
            By.XPATH,
            "//div[contains(@class,'mmMainMenu') and "
            "contains(normalize-space(.),'Отчёты на подпись')]"
        ))
    )
    js_click(driver, menu_item)
    WebDriverWait(driver, 30).until(
        EC.presence_of_element_located((By.CSS_SELECTOR, "div[name='GridEhrStatesSigns']"))
    )
    print("[Браузер] Страница загружена.")


def _fill_date(driver, field_name: str, value: str) -> None:
    container = driver.find_element(By.CSS_SELECTOR, f"div[name='{field_name}']")
    inp = container.find_element(By.CSS_SELECTOR, "input[type='text']")
    driver.execute_script("arguments[0].scrollIntoView(true);", inp)
    inp.click()
    time.sleep(0.3)
    inp.send_keys(Keys.CONTROL + "a")
    inp.send_keys(Keys.DELETE)
    js_set_value(driver, inp, value)
    time.sleep(0.5)


def _select_combo(driver, field_name: str, text: str) -> bool:
    """
    Открывает ComboBox и выбирает опцию по тексту.
    Dropdown может быть скрыт (display:none) — кликаем через JS.
    """
    container = driver.find_element(By.CSS_SELECTOR, f"div[name='{field_name}']")

    # Кликаем на кнопку-стрелку ComboBox (cmbb-button) чтобы открыть список
    cmbb_btn = container.find_element(By.CSS_SELECTOR, "div.cmbb-button")
    js_click(driver, cmbb_btn)
    time.sleep(1)

    list_name = f"ComboItemsList_{field_name}"

    # Опции — это <tr cmptype="ComboItem"> внутри списка.
    # Dropdown может быть display:none, поэтому ищем через presence, не visibility,
    # и кликаем через JS.
    try:
        # Ищем <tr> у которого внутри <span cont="itemcaption"> содержит нужный текст
        item = WebDriverWait(driver, 8).until(
            EC.presence_of_element_located((
                By.XPATH,
                f"//div[@name='{list_name}']"
                f"//tr[@cmptype='ComboItem']"
                f"[.//span[@cont='itemcaption' and contains(normalize-space(text()),'{text}')]]"
            ))
        )
        js_click(driver, item)
        time.sleep(0.5)
        # Проверяем что значение применилось — keyvalue должен стать "7"
        keyval = container.get_attribute("keyvalue")
        print(f"[Браузер] Выбрано «{text}», keyvalue={keyval!r}.")
        return True
    except Exception as e:
        print(f"[Браузер] Не удалось выбрать «{text}»: {e}")
        return False


def set_filters_and_search(driver) -> None:
    date_from, date_to = get_month_date_range()
    print(f"[Браузер] Даты: {date_from} — {date_to}")

    _fill_date(driver, "DsEhrStatesSigns_CREATE_DATE_FilterItem_BEGIN", date_from)
    _fill_date(driver, "DsEhrStatesSigns_CREATE_DATE_FilterItem_END", date_to)

    # Закрываем предупреждение о диапазоне дат
    time.sleep(1)
    close_alert_or_modal(driver, timeout=5)

    # Статус РЭМД
    print("[Браузер] Выбираем статус РЭМД...")
    _select_combo(driver, "DsEhrStatesSigns_REMD_STATUS_NUM_FilterItem", "Зарегистрирован в РЭМД")

    # Нажимаем «Найти»
    print(f"[Браузер] Нажимаем «Найти», ждём до {SEARCH_TIMEOUT} с...")
    search_btn = driver.find_element(By.CSS_SELECTOR, "div.searchFilter")
    js_click(driver, search_btn)

    time.sleep(2)
    close_alert_or_modal(driver, timeout=3)

    WebDriverWait(driver, SEARCH_TIMEOUT).until(
        EC.presence_of_element_located((
            By.XPATH,
            "//tr[@name='GridEhrStatesSigns_Row' and @cont='gridrow']"
        ))
    )
    print("[Браузер] Результаты загружены.")


def set_page_size_50(driver) -> None:
    print("[Браузер] Устанавливаем 50 записей на странице...")
    amount_div = driver.find_element(By.CSS_SELECTOR, "div.ctrl_range_amount")
    js_click(driver, amount_div)
    time.sleep(1)
    try:
        item_50 = WebDriverWait(driver, 5).until(
            EC.element_to_be_clickable((
                By.XPATH,
                "//div[contains(@class,'ctrl_range_amount_item') and contains(@onclick,'50')]"
            ))
        )
        js_click(driver, item_50)
        time.sleep(3)
        WebDriverWait(driver, PAGINATION_TIMEOUT).until(
            EC.presence_of_element_located((
                By.XPATH, "//tr[@name='GridEhrStatesSigns_Row' and @cont='gridrow']"
            ))
        )
        print("[Браузер] Установлено 50 записей.")
    except Exception as e:
        print(f"[Браузер] Не удалось установить 50 записей: {e}")


def collect_all_doctors(driver) -> set:
    """
    Собирает ФИО подписантов (SGN_AUTHOR, td[4]) со всех страниц.
    Также выводит первые 10 имён для диагностики сравнения.
    """
    found: set = set()
    page = 1

    while True:
        print(f"[Браузер] Страница {page}...")
        WebDriverWait(driver, 60).until(
            EC.presence_of_element_located((
                By.XPATH, "//tr[@name='GridEhrStatesSigns_Row' and @cont='gridrow']"
            ))
        )
        time.sleep(1)

        rows = driver.find_elements(
            By.XPATH,
            "//tr[@name='GridEhrStatesSigns_Row' and @cont='gridrow']"
        )

        page_names = set()
        for row_idx, row in enumerate(rows):
            cells = row.find_elements(By.TAG_NAME, "td")

            # Диагностика: первая строка первой страницы — печатаем ВСЕ ячейки
            if page == 1 and row_idx == 0:
                print(f"[Диагностика] Ячейки первой строки ({len(cells)} шт.):")
                for ci, cell in enumerate(cells):
                    print(f"  td[{ci}] = «{cell.text.strip()[:60]}»")

            if len(cells) > 4:
                name = cells[4].text.strip()
                if name:
                    short = make_short(name)
                    page_names.add(short)

        # Первая страница — примеры для диагностики
        if page == 1 and page_names:
            sample = list(page_names)[:5]
            print(f"[Диагностика] Примеры ключей с сайта: {sample}")

        found.update(page_names)
        print(f"[Браузер] Страница {page}: +{len(page_names)} (всего: {len(found)})")

        next_page_els = driver.find_elements(
            By.XPATH,
            f"//li[contains(@class,'ctrl_range_page') and "
            f"not(contains(@class,'active')) and "
            f"normalize-space(text())='{page + 1}']"
        )
        if not next_page_els:
            print(f"[Браузер] Последняя страница: {page}.")
            break

        js_click(driver, next_page_els[0])
        page += 1
        WebDriverWait(driver, 30).until(
            EC.presence_of_element_located((
                By.XPATH,
                f"//li[contains(@class,'ctrl_range_page') and "
                f"contains(@class,'active') and normalize-space(text())='{page}']"
            ))
        )
        time.sleep(1)

    print(f"[Браузер] Итого уникальных с сайта: {len(found)}")
    return found


# ─────────────────────────────────────────────
# Главная функция
# ─────────────────────────────────────────────

def main() -> None:
    excel_path = Path(EXCEL_FILE)
    if not excel_path.exists():
        raise FileNotFoundError(f"Файл не найден: {EXCEL_FILE}")

    wb, doctors = load_doctors_from_excel(str(excel_path))

    # Выводим примеры имён из Excel для сравнения
    print(f"[Диагностика] Примеры ФИО из Excel (первые 5):")
    for _, name in doctors[:5]:
        print(f"  «{name}»  ->  ключ: «{make_key(name)}»")

    driver = build_driver()
    try:
        login(driver)
        select_organization_and_role(driver)
        navigate_to_reports(driver)
        set_filters_and_search(driver)
        set_page_size_50(driver)
        found_set = collect_all_doctors(driver)
    except Exception as e:
        print(f"[ОШИБКА] {e}")
        import traceback
        traceback.print_exc()
        raise
    finally:
        driver.quit()
        print("[Браузер] Браузер закрыт.")

    print(f"\n[Диагностика] Все ключи с сайта ({len(found_set)} шт.):")
    for n in sorted(found_set):
        print(f"  «{n}»")

    update_excel(wb, str(excel_path), doctors, found_set)
    print("[Готово] Файл Excel обновлён.")


if __name__ == "__main__":
    main()