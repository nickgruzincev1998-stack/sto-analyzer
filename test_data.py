"""
Генерация тестового Excel — типичное СТО Казани.
Автосервис «АвтоМастер» на ул. Даурская, 3 месяца работы.
"""
import random
from datetime import datetime, timedelta
import pandas as pd
import numpy as np

random.seed(7)
np.random.seed(7)

START_DATE = datetime(2024, 3, 1)
END_DATE   = datetime(2024, 5, 31)

# ── Услуги (название, мин, макс, популярность) ────────────────────────
SERVICES = [
    ("Замена масла и фильтра",              1500,  2800, 22),
    ("Диагностика двигателя",                900,  1800, 14),
    ("Замена тормозных колодок (передние)", 2200,  3800, 12),
    ("Шиномонтаж 4 колеса + балансировка", 1800,  2600, 11),
    ("Развал-схождение",                   1400,  2200,  9),
    ("Замена свечей зажигания",            1200,  2600,  8),
    ("Замена тормозных дисков (пара)",     4500,  7500,  6),
    ("Диагностика подвески",                700,  1300,  5),
    ("Замена ремня ГРМ + ролики",          4200,  7000,  4),
    ("Замена амортизаторов (пара)",        5500, 10500,  4),
    ("Промывка инжектора",                 1800,  3200,  3),
    ("Замена охлаждающей жидкости",         900,  1600,  3),
    ("Замена воздушного фильтра",           350,   750,  3),
    ("Ремонт стартера / генератора",       3000,  5500,  2),
    ("Замена сцепления",                   7500, 14000,  2),
    ("Чистка дросселя + адаптация",        1200,  2000,  1),
    ("Замена топливного насоса",           3500,  6000,  1),
]

# ── Мастера (реалистичная казанская onomastika) ───────────────────────
MASTERS = [
    "Сафин Р.Р.",       # топ-мастер
    "Иванов А.В.",
    "Хайруллин Д.Ш.",
    "Петров С.Н.",
    "Гараев М.И.",
    "Зиятдинов Т.Р.",
]

# Вес загрузки мастеров (Сафин — самый загруженный)
MASTER_WEIGHTS = [28, 22, 18, 16, 10, 6]

# ── Клиенты ───────────────────────────────────────────────────────────
FIRST_NAMES = [
    "Александр", "Дмитрий", "Михаил", "Андрей", "Сергей",
    "Алексей", "Артём", "Максим", "Иван", "Николай",
    "Рустам", "Айрат", "Ильнар", "Радик", "Тимур",
    "Екатерина", "Анна", "Ольга", "Гузель", "Лилия",
]
LAST_NAMES = [
    "Иванов", "Петров", "Сидоров", "Козлов", "Новиков",
    "Морозов", "Волков", "Попов", "Лебедев", "Соколов",
    "Сафин", "Хайруллин", "Гараев", "Зиятдинов", "Нуриев",
    "Камалов", "Фаттахов", "Шарипов", "Мухаметов", "Галеев",
]

# ── Автомобили (топ в Казани) ─────────────────────────────────────────
CARS = [
    ("Lada Vesta",         28),
    ("Kia Rio",            16),
    ("Hyundai Solaris",    14),
    ("Lada Granta",        10),
    ("Toyota Camry",        7),
    ("Volkswagen Polo",     6),
    ("Renault Logan",       5),
    ("Skoda Rapid",         4),
    ("Nissan Almera",       3),
    ("Chevrolet Cobalt",    3),
    ("Ford Focus",          2),
    ("BMW 3 Series",        2),
]

STATUSES = ["Выполнен"] * 91 + ["Отменён"] * 4 + ["В работе"] * 5
PAYMENTS = ["Карта"] * 48 + ["Наличные"] * 38 + ["QR-код"] * 14


def make_clients(n=95):
    seen = set()
    clients = []
    while len(clients) < n:
        fn = random.choice(FIRST_NAMES)
        ln = random.choice(LAST_NAMES)
        key = f"{ln} {fn[0]}."
        if key not in seen:
            seen.add(key)
            phone = (f"+7 ({random.choice([843,987,927,917,960,950,987])}) "
                     f"{random.randint(100,999)}-{random.randint(10,99)}-"
                     f"{random.randint(10,99)}")
            clients.append({"name": key, "phone": phone})
    return clients


def weighted_datetime(start: datetime, end: datetime) -> datetime:
    """Больше заказов: вт-чт, 9-17ч. Меньше: пн-утро, пт-вечер, сб."""
    for _ in range(100):
        delta = (end - start).total_seconds()
        dt = start + timedelta(seconds=random.randint(0, int(delta)))
        wd = dt.weekday()
        # Пн–Пт гораздо чаще выходных
        if wd >= 5 and random.random() > 0.12:
            continue
        # Пик вт-чт
        peak_day = wd in (1, 2, 3)
        if not peak_day and random.random() > 0.65:
            continue
        # Рабочие часы 8–18
        h = random.choices(
            range(8, 19),
            weights=[3, 8, 12, 14, 13, 12, 11, 10, 9, 6, 2],
        )[0]
        return dt.replace(hour=h, minute=random.randint(0, 59), second=0)
    return start + timedelta(days=random.randint(0, (end - start).days))


def generate() -> pd.DataFrame:
    clients  = make_clients()
    svc_names   = [s[0] for s in SERVICES]
    svc_weights = [s[3] for s in SERVICES]
    car_names   = [c[0] for c in CARS]
    car_weights = [c[1] for c in CARS]

    # Постоянные клиенты: 40% клиентов придут 2-4 раза
    regulars = set(random.sample(range(len(clients)), k=int(len(clients) * 0.40)))

    rows = []
    order_id = 2401

    # Генерируем заказы: ~280 за 3 мес.
    client_pool = []
    for i, c in enumerate(clients):
        visits = random.randint(2, 4) if i in regulars else 1
        client_pool.extend([c] * visits)
    random.shuffle(client_pool)
    target = min(285, len(client_pool))

    for client in client_pool[:target]:
        si     = random.choices(range(len(SERVICES)), weights=svc_weights)[0]
        sname, pmin, pmax, _ = SERVICES[si]
        price  = round(random.randint(pmin, pmax) / 50) * 50

        dt     = weighted_datetime(START_DATE, END_DATE)
        master = random.choices(MASTERS, weights=MASTER_WEIGHTS)[0]
        status = random.choice(STATUSES)
        car    = random.choices(car_names, weights=car_weights)[0]

        rows.append({
            "№ Заказа":       f"ЗН-{order_id}",
            "Дата":           dt.strftime("%d.%m.%Y %H:%M"),
            "Клиент":         client["name"],
            "Телефон":        client["phone"],
            "Автомобиль":     car,
            "Услуга":         sname,
            "Сумма, руб":     price,
            "Мастер":         master,
            "Статус":         status,
            "Способ оплаты":  random.choice(PAYMENTS),
        })
        order_id += 1

    df = pd.DataFrame(rows)
    df["_dt"] = pd.to_datetime(df["Дата"], format="%d.%m.%Y %H:%M")
    df = df.sort_values("_dt").drop(columns=["_dt"]).reset_index(drop=True)
    return df


def main():
    print("Генерация данных — АвтоМастер, Казань (март–май 2024)...")
    df = generate()

    out = "kazan_sto.xlsx"
    df.to_excel(out, index=False)

    done    = df[df["Статус"] == "Выполнен"]
    rev     = done["Сумма, руб"].sum()
    clients = df["Клиент"].nunique()

    print(f"  Заказов всего:      {len(df)}")
    print(f"  Выполнено:          {len(done)}")
    print(f"  Уникальных клиентов:{clients}")
    print(f"  Выручка:            {rev:,.0f} руб.")
    print(f"  Средний чек:        {rev/len(done):,.0f} руб.")
    print(f"  Период:             {df['Дата'].iloc[0][:10]} — {df['Дата'].iloc[-1][:10]}")
    print(f"\nФайл: {out}")
    print("\nЗапуск анализа:")
    print(f'  python analyze_sto.py --file {out} --name "АвтоМастер (Казань)"')


if __name__ == "__main__":
    main()
