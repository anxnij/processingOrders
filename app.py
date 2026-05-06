import json
import mimetypes
import os
import smtplib
import subprocess
import sys
import threading
import tkinter as tk
from email.message import EmailMessage
from tkinter import filedialog, messagebox, ttk

import pandas as pd
import psycopg
from openpyxl import load_workbook

def get_base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def get_public_config_path() -> str:
    return os.path.join(get_base_dir(), "config.json")


def load_public_config() -> dict:
    default_config = {
        "HOST": "",
        "PORT": 5432,
        "DBNAME": "",
        "SMTP_HOST": "smtp.yandex.ru",
        "SMTP_PORT": 465
    }

    path = get_public_config_path()

    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                user_config = json.load(f)
            default_config.update(user_config)
        except Exception:
            pass

    return default_config


APP_CONFIG = load_public_config()

HOST = APP_CONFIG["HOST"]
PORT = int(APP_CONFIG["PORT"])
DBNAME = APP_CONFIG["DBNAME"]

RESULT_SHEET_NAME = "Результат"
TASK_NAME = "WeeklyOrdersUpdater"

SMTP_HOST = APP_CONFIG["SMTP_HOST"]
SMTP_PORT = int(APP_CONFIG["SMTP_PORT"])


root = None
status_var = None

WEEKDAY_MAP = {
    "Понедельник": "MON",
    "Вторник": "TUE",
    "Среда": "WED",
    "Четверг": "THU",
    "Пятница": "FRI",
    "Суббота": "SAT",
    "Воскресенье": "SUN",
}

SQL_QUERY = """
SELECT
    c.customer_group_new      AS customer_group_new,
    c.master_customer_banner  AS master_customer_banner,
    m.cbu_code                AS "cbu",
    m.cbu_long_name_ru        AS "Название продукта",
    m.cu_ean                  AS "ШК",
    s.so_number               AS "Номер заказа",
    o.so_date                 AS "Дата заказа"
FROM dm_cd.v_dm_primary_sales s
JOIN dm_cd.dim_material_planlib m
       ON s.material_code = m.material_code
JOIN dm_cd.v_dim_sales_customer c
       ON s.sales_customer_id = c.sales_customer_id
LEFT JOIN dm_cd.v_dm_orders o
       ON s.so_number = o.so_number
WHERE m.cu_ean = ANY(%(articles)s)
  AND c.customer_group_new IN ('KA', 'LMT-DT')
  AND o.so_date >= CURRENT_DATE - INTERVAL '7 days'
  AND o.so_date < CURRENT_DATE + INTERVAL '1 day'
ORDER BY m.cu_ean, s.so_number;
"""


def get_base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def get_config_path() -> str:
    return os.path.join(get_base_dir(), "task_updater_config.json")


def set_status(text: str):
    print(text)
    if root is not None and status_var is not None:
        root.after(0, lambda: status_var.set(text))


def save_config(data: dict):
    with open(get_config_path(), "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_config() -> dict:
    config_path = get_config_path()
    if not os.path.exists(config_path):
        raise RuntimeError("Не найден файл конфигурации автозапуска. Сначала настройте его в программе.")
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def test_db_connection(db_user: str, db_pass: str):
    with psycopg.connect(
        host=HOST,
        port=PORT,
        dbname=DBNAME,
        user=db_user,
        password=db_pass,
        connect_timeout=20
    ) as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT 1;")
            cur.fetchone()


def read_articles_from_first_sheet(file_path: str) -> list[str]:
    df = pd.read_excel(file_path, sheet_name=0, header=None)

    if df.empty:
        raise RuntimeError("Первый лист файла пустой.")

    first_col = df.iloc[:, 0]
    articles = []

    for val in first_col:
        if pd.isna(val):
            continue

        article = str(val).strip()
        if not article:
            continue

        if article.endswith(".0"):
            article = article[:-2]

        articles.append(article)

    unique_articles = list(dict.fromkeys(articles))

    if not unique_articles:
        raise RuntimeError("На первом листе не найдено ни одного артикула в первом столбце.")

    return unique_articles


def fetch_data(db_user: str, db_pass: str, articles: list[str]) -> pd.DataFrame:
    with psycopg.connect(
        host=HOST,
        port=PORT,
        dbname=DBNAME,
        user=db_user,
        password=db_pass,
        connect_timeout=20
    ) as conn:
        df = pd.read_sql(
            SQL_QUERY,
            conn,
            params={"articles": articles}
        )

    if "Дата заказа" in df.columns:
        df["Дата заказа"] = pd.to_datetime(df["Дата заказа"], errors="coerce")

    return df


def write_result_to_second_sheet(file_path: str, result_df: pd.DataFrame):
    workbook = load_workbook(file_path)

    if RESULT_SHEET_NAME in workbook.sheetnames:
        ws = workbook[RESULT_SHEET_NAME]
        workbook.remove(ws)

    workbook.create_sheet(RESULT_SHEET_NAME)
    workbook.save(file_path)
    workbook.close()

    with pd.ExcelWriter(
        file_path,
        engine="openpyxl",
        mode="a",
        if_sheet_exists="replace"
    ) as writer:
        result_df.to_excel(writer, sheet_name=RESULT_SHEET_NAME, index=False)

    workbook = load_workbook(file_path)
    ws = workbook[RESULT_SHEET_NAME]

    header_map = {}
    for cell in ws[1]:
        header_map[cell.value] = cell.column

    if "Дата заказа" in header_map:
        col_idx = header_map["Дата заказа"]
        for row in range(2, ws.max_row + 1):
            cell = ws.cell(row=row, column=col_idx)
            if cell.value:
                cell.number_format = "dd.mm.yyyy"

    workbook.save(file_path)
    workbook.close()


def parse_recipients(raw_text: str) -> list[str]:
    raw_text = raw_text.replace(";", ",").replace("\n", ",")
    recipients = [item.strip() for item in raw_text.split(",") if item.strip()]

    unique_recipients = list(dict.fromkeys(recipients))

    if not unique_recipients:
        raise RuntimeError("Не указан ни один получатель письма.")

    return unique_recipients


def send_email_with_attachment(
    sender_email: str,
    sender_password: str,
    recipients: list[str],
    file_path: str
):
    if not os.path.exists(file_path):
        raise RuntimeError("Файл для отправки не найден.")

    msg = EmailMessage()
    msg["Subject"] = "Еженедельная выгрузка заказов"
    msg["From"] = sender_email
    msg["To"] = ", ".join(recipients)

    msg.set_content(
        "Здравствуйте!\n\n"
        "Во вложении находится автоматически сформированный файл с еженедельной выгрузкой заказов.\n\n"
        "Письмо отправлено автоматически."
    )

    mime_type, _ = mimetypes.guess_type(file_path)
    if mime_type:
        maintype, subtype = mime_type.split("/", 1)
    else:
        maintype, subtype = "application", "octet-stream"

    with open(file_path, "rb") as f:
        file_data = f.read()

    msg.add_attachment(
        file_data,
        maintype=maintype,
        subtype=subtype,
        filename=os.path.basename(file_path)
    )

    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT) as server:
        server.login(sender_email, sender_password)
        server.send_message(msg)


def update_file_logic(db_user: str, db_pass: str, file_path: str) -> str:
    set_status("Проверка подключения к БД...")
    test_db_connection(db_user, db_pass)

    set_status("Чтение артикулов из первого листа...")
    articles = read_articles_from_first_sheet(file_path)

    set_status(f"Найдено артикулов: {len(articles)}. Выполняется запрос за последние 7 дней...")
    result_df = fetch_data(db_user, db_pass, articles)

    set_status("Запись результата во второй лист...")
    write_result_to_second_sheet(file_path, result_df)

    return file_path


def get_scheduler_command() -> str:
    if getattr(sys, "frozen", False):
        exe_path = sys.executable
        return f'"{exe_path}" --auto'
    else:
        python_exe = sys.executable
        script_path = os.path.abspath(__file__)
        return f'"{python_exe}" "{script_path}" --auto'


def create_windows_task(weekday_ru: str, time_str: str):
    weekday_code = WEEKDAY_MAP[weekday_ru]
    command = get_scheduler_command()

    subprocess.run(
        [
            "schtasks",
            "/Create",
            "/SC", "WEEKLY",
            "/D", weekday_code,
            "/ST", time_str,
            "/TN", TASK_NAME,
            "/TR", command,
            "/F"
        ],
        check=True,
        capture_output=True,
        text=True
    )


def delete_windows_task():
    subprocess.run(
        [
            "schtasks",
            "/Delete",
            "/TN", TASK_NAME,
            "/F"
        ],
        check=True,
        capture_output=True,
        text=True
    )


def validate_time_format(time_str: str) -> bool:
    parts = time_str.split(":")
    if len(parts) != 2:
        return False

    hh, mm = parts
    if not (hh.isdigit() and mm.isdigit()):
        return False

    hh_i = int(hh)
    mm_i = int(mm)

    return 0 <= hh_i <= 23 and 0 <= mm_i <= 59


def enable_autorun():
    db_user = entry_user.get().strip()
    db_pass = entry_pass.get()
    file_path = entry_file.get().strip()
    weekday_ru = combo_day.get().strip()
    time_str = entry_time.get().strip()

    yandex_email = entry_email.get().strip()
    yandex_password = entry_email_pass.get().strip()
    recipients_raw = text_recipients.get("1.0", tk.END).strip()

    if not db_user or not db_pass:
        messagebox.showerror("Ошибка", "Введите логин и пароль для доступа к БД.")
        return

    if not file_path:
        messagebox.showerror("Ошибка", "Укажите путь к файлу.")
        return

    if not os.path.exists(file_path):
        messagebox.showerror("Ошибка", "Указанный файл не найден.")
        return

    if weekday_ru not in WEEKDAY_MAP:
        messagebox.showerror("Ошибка", "Выберите корректный день недели.")
        return

    if not validate_time_format(time_str):
        messagebox.showerror("Ошибка", "Введите время в формате ЧЧ:ММ, например 09:00.")
        return

    if not yandex_email:
        messagebox.showerror("Ошибка", "Введите аккаунт Яндекс Почты.")
        return

    if not yandex_password:
        messagebox.showerror("Ошибка", "Введите пароль приложения / IMAP-SMTP пароль Яндекс Почты.")
        return

    try:
        recipients = parse_recipients(recipients_raw)
    except Exception as e:
        messagebox.showerror("Ошибка", str(e))
        return

    try:
        set_status("Проверка подключения к БД...")
        test_db_connection(db_user, db_pass)

        save_config({
            "db_user": db_user,
            "db_pass": db_pass,
            "file_path": file_path,
            "weekday_ru": weekday_ru,
            "time_str": time_str,
            "yandex_email": yandex_email,
            "yandex_password": yandex_password,
            "recipients": recipients
        })

        create_windows_task(weekday_ru, time_str)

        messagebox.showinfo(
            "Готово",
            "Автозапуск установлен.\n\n"
            f"День: {weekday_ru}\n"
            f"Время: {time_str}\n\n"
            "После еженедельного обновления файл будет автоматически отправлен получателям."
        )
        set_status("Автозапуск установлен")
    except subprocess.CalledProcessError as e:
        err = e.stderr.strip() if e.stderr else str(e)
        messagebox.showerror("Ошибка", f"Не удалось создать задачу в Планировщике Windows.\n\n{err}")
        set_status("Ошибка")
    except Exception as e:
        messagebox.showerror("Ошибка", str(e))
        set_status("Ошибка")


def disable_autorun():
    try:
        delete_windows_task()
        messagebox.showinfo("Готово", "Автозапуск отключен.")
        set_status("Автозапуск отключен")
    except subprocess.CalledProcessError as e:
        err = e.stderr.strip() if e.stderr else str(e)
        messagebox.showerror("Ошибка", f"Не удалось удалить задачу.\n\n{err}")
        set_status("Ошибка")
    except Exception as e:
        messagebox.showerror("Ошибка", str(e))
        set_status("Ошибка")


def run_update(db_user: str, db_pass: str, file_path: str):
    try:
        updated_file = update_file_logic(
            db_user=db_user,
            db_pass=db_pass,
            file_path=file_path
        )

        if root is not None:
            root.after(
                0,
                lambda: messagebox.showinfo(
                    "Готово",
                    f"Файл успешно обновлен:\n{updated_file}"
                )
            )
            root.after(0, lambda: status_var.set("Готово"))
        else:
            print(f"Файл успешно обновлен: {updated_file}")

    except Exception as e:
        if root is not None:
            root.after(0, lambda: messagebox.showerror("Ошибка", str(e)))
            root.after(0, lambda: status_var.set("Ошибка"))
        else:
            print(f"Ошибка: {e}")
            raise
    finally:
        if root is not None:
            root.after(0, lambda: btn_update.config(state="normal", text="Обновить файл сейчас"))


def browse_file():
    file_path = filedialog.askopenfilename(
        title="Выберите файл для обновления",
        filetypes=[
            ("Excel files", "*.xlsx *.xls"),
            ("All files", "*.*")
        ]
    )
    if file_path:
        entry_file.delete(0, tk.END)
        entry_file.insert(0, file_path)


def on_update():
    db_user = entry_user.get().strip()
    db_pass = entry_pass.get()
    file_path = entry_file.get().strip()

    if not db_user or not db_pass:
        messagebox.showerror("Ошибка", "Введите логин и пароль для доступа к БД.")
        return

    if not file_path:
        messagebox.showerror("Ошибка", "Укажите путь к файлу, который нужно обновить.")
        return

    btn_update.config(state="disabled", text="Обновление...")

    threading.Thread(
        target=run_update,
        args=(db_user, db_pass, file_path),
        daemon=True
    ).start()


def fill_form_from_config():
    try:
        cfg = load_config()
    except Exception:
        return

    entry_user.delete(0, tk.END)
    entry_user.insert(0, cfg.get("db_user", ""))

    entry_pass.delete(0, tk.END)
    entry_pass.insert(0, cfg.get("db_pass", ""))

    entry_file.delete(0, tk.END)
    entry_file.insert(0, cfg.get("file_path", ""))

    saved_day = cfg.get("weekday_ru", "Понедельник")
    if saved_day in WEEKDAY_MAP:
        combo_day.set(saved_day)

    entry_time.delete(0, tk.END)
    entry_time.insert(0, cfg.get("time_str", "09:00"))

    entry_email.delete(0, tk.END)
    entry_email.insert(0, cfg.get("yandex_email", ""))

    entry_email_pass.delete(0, tk.END)
    entry_email_pass.insert(0, cfg.get("yandex_password", ""))

    recipients = cfg.get("recipients", [])
    if recipients:
        text_recipients.delete("1.0", tk.END)
        text_recipients.insert("1.0", "\n".join(recipients))


def run_auto_mode():
    cfg = load_config()

    updated_file = update_file_logic(
        db_user=cfg["db_user"],
        db_pass=cfg["db_pass"],
        file_path=cfg["file_path"]
    )

    recipients = cfg.get("recipients", [])
    yandex_email = cfg.get("yandex_email", "").strip()
    yandex_password = cfg.get("yandex_password", "").strip()

    if yandex_email and yandex_password and recipients:
        set_status("Отправка письма получателям...")
        send_email_with_attachment(
            sender_email=yandex_email,
            sender_password=yandex_password,
            recipients=recipients,
            file_path=updated_file
        )
        set_status("Файл обновлен и отправлен по почте")
    else:
        set_status("Файл обновлен, но почтовые настройки не заполнены")


if "--auto" in sys.argv:
    run_auto_mode()
    sys.exit(0)


root = tk.Tk()
root.title("Обновление файла")
root.geometry("760x660")
root.resizable(False, False)

tk.Label(root, text="Доступ к БД (логин/пароль):").pack(pady=(14, 6))

frm_auth = tk.Frame(root)
frm_auth.pack()

tk.Label(frm_auth, text="Логин").grid(row=0, column=0, padx=6, pady=4, sticky="e")
entry_user = tk.Entry(frm_auth, width=30)
entry_user.grid(row=0, column=1, padx=6, pady=4)

tk.Label(frm_auth, text="Пароль").grid(row=1, column=0, padx=6, pady=4, sticky="e")
entry_pass = tk.Entry(frm_auth, width=30, show="*")
entry_pass.grid(row=1, column=1, padx=6, pady=4)

tk.Label(root, text="Файл для обновления:").pack(pady=(14, 6))

frm_file = tk.Frame(root)
frm_file.pack()

entry_file = tk.Entry(frm_file, width=52)
entry_file.grid(row=0, column=0, padx=6, pady=4)

btn_browse = tk.Button(frm_file, text="Обзор", command=browse_file, width=12)
btn_browse.grid(row=0, column=1, padx=6, pady=4)

btn_update = tk.Button(root, text="Обновить файл сейчас", command=on_update, width=24)
btn_update.pack(pady=(18, 10))

sep1 = ttk.Separator(root, orient="horizontal")
sep1.pack(fill="x", padx=20, pady=8)

tk.Label(root, text="Настройки почты Яндекс:").pack(pady=(8, 6))

frm_email = tk.Frame(root)
frm_email.pack()

tk.Label(frm_email, text="Яндекс почта").grid(row=0, column=0, padx=6, pady=4, sticky="e")
entry_email = tk.Entry(frm_email, width=36)
entry_email.grid(row=0, column=1, padx=6, pady=4)

tk.Label(frm_email, text="Пароль IMAP/SMTP").grid(row=1, column=0, padx=6, pady=4, sticky="e")
entry_email_pass = tk.Entry(frm_email, width=36, show="*")
entry_email_pass.grid(row=1, column=1, padx=6, pady=4)

tk.Label(root, text="Получатели (по одному на строке или через запятую):").pack(pady=(12, 6))

text_recipients = tk.Text(root, width=60, height=6)
text_recipients.pack()

sep2 = ttk.Separator(root, orient="horizontal")
sep2.pack(fill="x", padx=20, pady=12)

tk.Label(root, text="Автозапуск по расписанию (Планировщик Windows):").pack(pady=(4, 6))

frm_schedule = tk.Frame(root)
frm_schedule.pack()

tk.Label(frm_schedule, text="День").grid(row=0, column=0, padx=6, pady=4, sticky="e")
combo_day = ttk.Combobox(
    frm_schedule,
    values=list(WEEKDAY_MAP.keys()),
    state="readonly",
    width=18
)
combo_day.grid(row=0, column=1, padx=6, pady=4)
combo_day.set("Понедельник")

tk.Label(frm_schedule, text="Время").grid(row=0, column=2, padx=6, pady=4, sticky="e")
entry_time = tk.Entry(frm_schedule, width=10)
entry_time.grid(row=0, column=3, padx=6, pady=4)
entry_time.insert(0, "09:00")

frm_buttons = tk.Frame(root)
frm_buttons.pack(pady=12)

btn_enable_auto = tk.Button(
    frm_buttons,
    text="Установить автозапуск",
    command=enable_autorun,
    width=22
)
btn_enable_auto.grid(row=0, column=0, padx=8)

btn_disable_auto = tk.Button(
    frm_buttons,
    text="Отключить автозапуск",
    command=disable_autorun,
    width=22
)
btn_disable_auto.grid(row=0, column=1, padx=8)

status_var = tk.StringVar(value="Работает только в корпоративной сети")
tk.Label(root, textvariable=status_var).pack(pady=(8, 8))

fill_form_from_config()

root.mainloop()