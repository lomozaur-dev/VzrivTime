"""
Расчёт времени взрывного цикла (переноска ВМ + заряжание) — методика:
элементные нормы Сб. 89 «Взрывные работы» / ЕНиР, переноска — § Е1-19
(грузы, требующие особой осторожности, 2 разр.).

Все нормы — константы в начале файла: сверить с действующим ЕНиР И
и править только их. Все поля ввода открываются пустыми — вводятся
реальные данные паспорта БВР. Программа ничего не додумывает.

Переносимый вес — константа: лимит 12 кг на человека (ФНП 494),
масса СИ — константа 2 кг. Первая ходка всегда 12 кг.
"""

import math
import tkinter as tk
from datetime import datetime
from docx import Document
from docx.shared import Cm, Pt
from tkinter import ttk, messagebox

# ---------------- НОРМЫ (править только здесь) ----------------
N_OSMOTR = 8.0  # осмотр и проверка забоя, мин
N_BOEVIK = 0.2  # изготовление боевиков, мин на 1 боевик (по норме на 100 шт)
NORM_ZARYAD = [
    (1.25, 0.76),
    (1.75, 0.71),
    (2.25, 0.66),
    (2.75, 0.61),
    (3.25, 0.57),
]  # Сб. № 89, табл. 3.2: заряжание и забойка, мин на 1 м шпура (вручную, огневое взрывание)


def norm_zaryad(glubina):
    for granica, norma in NORM_ZARYAD:
        if glubina <= granica:
            return norma
    return NORM_ZARYAD[-1][1]  # глубже 3,25 м — по последней графе


N_MONTAZH = 8.0  # монтаж ЭД-ДШ, проверка сети, взрывание, мин
N_ISKRA = 5.0  # укрытие забоя, отход людей (ИСКРА Ш), мин

E19_BASE = 1.5  # чел.-ч/т за первые 10 м приведённого расстояния
E19_ADD = 0.56  # чел.-ч/т за каждые следующие 10 м

S_SI = 2.0  # масса СИ в первом рейсе, кг (константа)
LIM_CHEL = 12.0  # лимит переносимого веса одним человеком, кг (ФНП 494)
REIS_DVA = 24.0  # рейс вдвоём (2 x лимит), кг

PODEM_K = 10.0  # 1 м набора высоты = 10 м приведённого расстояния
K_UGLA_MAX = 0.04  # прибавка K угла при 30° наклона шпуров
K_UGLA_OT = 30.0
K_PODEM_SHAG = 0.05  # прибавка K подъёма за каждые 15 м набора
K_PODEM_OT = 15.0
K_VISOTA = 1.43  # высота забоя свыше 2,0 м: 0,70 к норме выработки -> 1/0,70 = 1,43 к норме времени (Сб. № 89, табл. 3.16)

PRIMECHANIE = (
    "Примечание. Расчёт выполнен для условий передвижения по ровной поверхности "
    "и нормальных условий заряжания. При передвижении по лестницам, наклонным "
    "или загромождённым выработкам время доставки ВМ и заряжания может быть "
    "увеличено (поправочные коэффициенты — Сб. № 89)."
)
# ---------------------------------------------------------------

# ---------------- НОРМАТИВНАЯ БАЗА ДЛЯ DOCX ----------------
NORM_BASE = [
    "§ Е1-19 ЕНиР, сборник Е1 «Внутрипостроечные транспортные работы», вып. 1 — норма на переноску грузов на себе и на носилках, строка 6 (особая осторожность);",
    "Техническая часть ЕНиР Е1 — правило приведённого расстояния: 1 м подъёма = 10 м горизонтального пути; некратные 10 м расстояния округляются до полных 10 м;",
    "Сборник 90 «Горнопроходческие работы», табл. 20 — перемещение материалов сверх учтённых в нормах расстояний нормируется по сборнику 1;",
    "Сборник № 89 «Взрывные работы» — нормы на заряжание и взрывание;",
    "ЕНиР И «Горнопроходческие и нарезные работы» — при наличии действующей на предприятии нормы на переноску грузов в выработках с углом 30° и выше имеет приоритет;",
    "Приказ Ростехнадзора от 01.12.2020 № 494 — порядок переноски и хранения ВМ, боевики изготавливаются заранее;",
    "Приказ Минтруда России от 28.10.2020 № 753н, п. 34 — предельно допустимая масса разового подъёма (мужчины — 50 кг);",
    "СанПиН 1.2.3685-21 — допустимая масса груза при перемещении вручную;",
    "ГОСТ Р ИСО 11228-1-2009 — эргономические требования к подъёму и переноске.",
]


def sohranit_docx(put, d):
    """Отчёт в Word: исходные данные, нормативная база, элементы времени
    с основаниями, поправочные коэффициенты, пересчёт итога."""
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(12)

    p = doc.add_paragraph()
    r = p.add_run("РАСЧЁТ ВРЕМЕННЫХ ПАРАМЕТРОВ ЦИКЛА ВЗРЫВАНИЯ")
    r.bold = True
    p.alignment = 1

    doc.add_heading("1. Исходные данные", level=1)
    t = doc.add_table(rows=1, cols=2)
    t.style = "Table Grid"
    t.rows[0].cells[0].text = "Параметр"
    t.rows[0].cells[1].text = "Значение"
    for name, val in d["ishod"]:
        row = t.add_row()
        row.cells[0].text = name
        row.cells[1].text = val

    doc.add_heading("2. Нормативная база", level=1)
    for s in NORM_BASE:
        doc.add_paragraph(s, style="List Bullet")

    doc.add_heading("3. Расчёт элементов времени", level=1)
    t = doc.add_table(rows=1, cols=3)
    t.style = "Table Grid"
    for i, h in enumerate(("Элемент времени", "Время, мин", "Основание")):
        t.rows[0].cells[i].text = h
    for row_data in d["elementy"]:
        row = t.add_row()
        if len(row_data) == 1:  # строка-раздел
            c = row.cells[0].merge(row.cells[2])
            c.text = row_data[0]
            for par in c.paragraphs:
                for run in par.runs:
                    run.bold = True
        else:
            el, v, osn = row_data
            row.cells[0].text = el
            row.cells[1].text = v
            row.cells[2].text = osn

    doc.add_heading("4. Поправочные коэффициенты", level=1)
    t = doc.add_table(rows=1, cols=4)
    t.style = "Table Grid"
    for i, h in enumerate(("Условие", "Коэффициент", "Основание", "Применение")):
        t.rows[0].cells[i].text = h
    for usl, k, osn, prim in d["koef"]:
        row = t.add_row()
        row.cells[0].text = usl
        row.cells[1].text = k
        row.cells[2].text = osn
        row.cells[3].text = prim
    doc.add_paragraph(
        "Коэффициенты перемножаются, если условия действуют одновременно."
    )

    doc.add_heading("5. Пересчёт итога", level=1)
    for s in d["itog"]:
        doc.add_paragraph(s)

    doc.save(put)


def reisy(massa_vv):
    """Разбивка ВМ на рейсы: первый всегда 12 кг (10 кг ВВ + 2 кг СИ),
    остаток ВВ — равными частями, кратными 2 кг (наибольшая часть идёт раньше).
    Число ходок — столько же, сколько вышло бы при лимите 24 кг."""
    reis = []
    ost = massa_vv
    if ost <= LIM_CHEL - S_SI:
        return [ost + S_SI]
    reis.append(LIM_CHEL)  # 12 кг: ВВ + СИ
    ost -= LIM_CHEL - S_SI
    n = math.ceil(ost / REIS_DVA)  # ходок столько же, сколько при лимите 24
    q = (ost // n // 2) * 2  # базовая часть, кратная 2 кг
    reis += [q] * n
    rem = round(ost - q * n, 6)  # докладка по 2 кг в первые ходки
    i = len(reis) - n
    while rem > 1e-6:
        add = 2 if rem >= 2 else 1  # нечётный кг уходит в наибольшую часть
        reis[i] += add
        rem -= add
        i += 1
    return reis


def stavka(priv):
    """чел.-ч/т по § Е1-19: 1,5 за первые 10 м + 0,56 за каждые следующие."""
    if priv <= 10.0:
        return E19_BASE
    n = max(1.0, math.ceil((priv - 10.0) / 10.0 - 1e-9))
    return E19_BASE + E19_ADD * n


def vremya_reisa(massa_kg, priv):
    return (massa_kg / 1000.0) * stavka(priv) * 60.0


def bazovyi_cikl(n_shpurov, glubina):
    zaryad = norm_zaryad(glubina) * glubina * n_shpurov
    return (N_OSMOTR + N_BOEVIK * n_shpurov + N_MONTAZH + N_ISKRA + zaryad), zaryad


def fmt_mm(minuty):
    m = round(minuty)
    return f"{m // 60} ч {m % 60:02d} мин"


def fmt_uch(ug):
    """Один участок: '10 м вверх +30°', '20 м вниз -36°' или '10 м по прямой'."""
    ug_str = f"{abs(ug):.1f}".rstrip("0").rstrip(".").replace(".", ",")
    if abs(ug) < 1e-9:
        return "по прямой"
    return f"{'вверх' if ug > 0 else 'вниз'} {'+' if ug > 0 else '-'}{ug_str}°"


def rasschet(uchastki, massa_vv, n_shpurov, glubina, naklon, visota=False):
    """Возвращает (отчёт для окна, данные для docx)."""
    dlina = nabbor = 0.0
    detali = []
    for d, ug in uchastki:
        nb = d * math.sin(math.radians(ug))
        dlina += d
        nabbor += nb
        detali.append((d, ug, nb))
    priv = dlina + PODEM_K * nabbor

    reis = reisy(massa_vv)
    t_per = [vremya_reisa(m, priv) for m in reis]
    perenoska = sum(t_per)
    est_marshrut = any(d > 0 for d, _ in uchastki)
    if not est_marshrut:
        reis, t_per, perenoska = [], [], 0.0
    k_ugla = 1.0 + K_UGLA_MAX * naklon / K_UGLA_OT
    k_podem = 1.0 + K_PODEM_SHAG * nabbor / K_PODEM_OT
    k_visota = K_VISOTA if visota else 1.0
    k_obsh = k_ugla * k_podem * k_visota
    baza, zaryad = bazovyi_cikl(n_shpurov, glubina)
    cikl = baza * k_obsh

    OSNOV_PER = "приказ Ростехнадзора № 494, п. 51: ВМ не более 10 кг при совместной переноске с СИ,без СИ в сумках — до 24 кг, п. 52,ЕНиР § Е1-19, стр. 6 (особая осторожность)"
    OSNOV_CIKL = "Сб. № 89 «Взрывные работы»"
    OSNOV_BOEV = "ЕНиР, изготовление патронов-боевиков (норма на 100 шт.)"
    OSNOV_KOEF = "ЕНиР № 86/8-3, табл. 3.8; ЕНиР ч. I § 11"

    L = []
    L.append("ИСХОДНЫЕ ДАННЫЕ")
    L.append("  ВВ: аммонит 6ЖВ; СИ: ИСКРА Ш, детонирование через ЭД-ДШ")
    L.append(
        f"  ВВ всего: {massa_vv:.1f} кг | шпуров: {n_shpurov:.0f} | "
        f"глубина: {glubina:.1f} м | наклон: {naklon:.0f}°"
    )
    L.append("")
    if est_marshrut:
        L.append("МАРШРУТ ПЕРЕНОСА")
        for d, ug, nb in detali:
            L.append(f"  {d:.1f} м {fmt_uch(ug)}  ->  набор {nb:.1f} м")
        L.append(
            f"  Итого: длина {dlina:.1f} м, набор {nabbor:.1f} м | "
            f"Приведённое расстояние: {priv:.0f} м"
        )
        L.append("")
        L.append(f"ПЕРЕНОСКА ВМ ({OSNOV_PER})")
        for i, (m, t) in enumerate(zip(reis, t_per), 1):
            L.append(f"  Рейс {i}: {m:.1f} кг  ->  {t:.0f} мин")
        L.append(f"  Итого переноска: {perenoska:.0f} мин")
    else:
        L.append(
            "МАРШРУТ ПЕРЕНОСА: не задан — время доставки ВМ не учитывается.\n"
            "  Для учёта укажите участки маршрута (длина и угол) в блоке «Маршрут»."
        )
    L.append("")
    L.append("ЦИКЛ ВЗРЫВАНИЯ — элементные нормы (Сб. 89 / ЕНиР)")
    L.append(f"  Осмотр и проверка забоя{'':24}{N_OSMOTR:.1f} мин")
    L.append(
        f"  Изготовление боевиков {n_shpurov:.0f} шт"
        f"{'':14}{N_BOEVIK * n_shpurov:.1f} мин"
    )
    L.append(
        f"  Заряжание {n_shpurov:.0f} шпуров × {glubina:.1f} м"
        f" × {norm_zaryad(glubina):.2f} мин/м{'':2}{zaryad:.1f} мин"
    )
    L.append(f"  Монтаж ЭД-ДШ, проверка сети, взрывание{'':9}{N_MONTAZH:.1f} мин")
    L.append(f"  Укрытие забоя, отход людей (ИСКРА Ш){'':14}{N_ISKRA:.1f} мин")
    L.append(f"  База до коэффициентов:{'':26}{baza:.1f} мин")
    L.append(
        f"  K угол шпуров {k_ugla:.2f} x K подъём {k_podem:.2f}"
        + (f" x K высота {k_visota:.2f}" if visota else "")
        + f" = {k_obsh:.2f}"
    )
    L.append(f"  Итого цикл взрывания: {fmt_mm(cikl)}")
    L.append("")
    L.append("СВОДКА ЦИКЛА")
    L.append(
        f"  Переноска ВМ .......... {perenoska:.0f} мин"
        + ("" if est_marshrut else "  (маршрут не задан)")
    )
    L.append(f"  Цикл взрывания ........ {fmt_mm(cikl)}")
    L.append("=" * 52)
    L.append(f"ИТОГО «пришёл — занёс ВМ — зарядил — ушёл»: {fmt_mm(perenoska + cikl)}")

    elementy = []
    if est_marshrut:
        elementy.append(("ПЕРЕНОСКА ВМ",))
        for i, m in enumerate(reis):
            elementy.append((f"Рейс {i + 1}: {m:.1f} кг", f"{t_per[i]:.0f}", OSNOV_PER))
        elementy.append(("Итого переноска", f"{perenoska:.0f}", OSNOV_PER))
    else:
        elementy.append(
            (
                "ПЕРЕНОСКА ВМ — маршрут не задан, время доставки не учитывается",
                "0",
                OSNOV_PER,
            )
        )
    elementy.append(("ЦИКЛ ВЗРЫВАНИЯ",))
    elementy.append(("Осмотр и проверка забоя", f"{N_OSMOTR:.1f}", OSNOV_CIKL))
    elementy.append(
        (
            f"Изготовление боевиков ({n_shpurov:.0f} шт)",
            f"{N_BOEVIK * n_shpurov:.1f}",
            OSNOV_BOEV,
        )
    )
    elementy.append(
        (
            f"Заряжание и забойка ({n_shpurov:.0f} шпуров × {glubina:.1f} м"
            f" × {norm_zaryad(glubina):.2f} мин/м)",
            f"{zaryad:.1f}",
            OSNOV_CIKL,
        )
    )
    elementy.append(
        ("Монтаж ЭД-ДШ, проверка сети, взрывание", f"{N_MONTAZH:.1f}", OSNOV_CIKL)
    )
    elementy.append(("Укрытие забоя, отход людей", f"{N_ISKRA:.1f}", OSNOV_CIKL))
    elementy.append(("База до коэффициентов", f"{baza:.1f}", OSNOV_CIKL))

    data = {
        "ishod": [
            ("Масса ВВ всего", f"{massa_vv:.1f} кг"),
            ("Шпуров", f"{n_shpurov:.0f}"),
            ("Глубина шпура", f"{glubina:.1f} м"),
            ("Наклон шпуров", f"{naklon:.0f}°"),
            ("Высота забоя", "свыше 2,0 м" if visota else "до 2,0 м"),
            (
                "Маршрут",
                (
                    " + ".join(f"{dl:.0f} м {fmt_uch(ug)}" for dl, ug in uchastki)
                    + f"; набор {nabbor:.1f} м"
                )
                if est_marshrut
                else "не задан",
            ),
            ("Приведённое расстояние", f"{priv:.0f} м" if est_marshrut else "—"),
            (
                "Рейсы, кг",
                (", ".join(f"{m:.1f}" for m in reis) + f"  ({len(reis)} ходок)")
                if est_marshrut
                else "нет",
            ),
        ],
        "elementy": elementy,
        "koef": [
            (
                f"Шпуры под углом более 30° (факт {naklon:.0f}°)",
                f"{k_ugla:.2f}".replace(".", ","),
                "Сб. № 89, табл. 3.16",
                "применяется" if naklon > K_UGLA_OT else "не применяется",
            ),
            (
                "Высота забоя свыше 2,0 м (0,70 к выработке)",
                f"{K_VISOTA:.2f}".replace(".", ","),
                "Сб. № 89, табл. 3.16",
                "применяется" if visota else "не применяется",
            ),
            ("Обводнённый забой", "1,05", "Сб. № 89", "не применяется"),
            (
                f"Подъём от основного горизонта (+3% за каждые 10 м; {nabbor:.1f} м)",
                f"{k_podem:.2f}".replace(".", ","),
                OSNOV_KOEF,
                "применяется" if nabbor > 0 else "не применяется",
            ),
        ],
        "itog": [
            f"К = {k_ugla:.2f} × {k_podem:.2f}"
            + (f" × {k_visota:.2f}" if visota else "")
            + f" = {k_obsh:.2f}",
            f"База до коэффициентов: {baza:.1f} мин → цикл взрывания: {fmt_mm(cikl)}",
            f"Переноска ВМ: {perenoska:.0f} мин"
            + ("" if est_marshrut else " (маршрут не задан, время не учитывается)")
            + f" ({OSNOV_PER})",
            f"ИТОГО (пришёл — занёс ВМ — зарядил — ушёл): {fmt_mm(perenoska + cikl)}",
            PRIMECHANIE,
        ],
    }
    return "\n".join(L), data


class App:
    def __init__(self, root):
        self.root = root
        root.title("Расчёт времени взрывного цикла — элементные нормы (Сб. 89)")
        self.rows = []

        self.lf1 = ttk.LabelFrame(root, text="Маршрут переноска ВМ (участки)")
        self.lf1.pack(fill="x", padx=8, pady=(8, 4))
        ttk.Label(self.lf1, text="Длина, м").grid(row=0, column=0, padx=4, pady=2)
        ttk.Label(self.lf1, text="Угол, ° (+ подъём / − спуск)").grid(
            row=0, column=1, padx=4, pady=2
        )

        self.add_row()  # первая строка маршрута

        self.lf2 = ttk.LabelFrame(root, text="ВВ и шпуры")
        self.lf2.pack(fill="x", padx=8, pady=4)
        self.e_vv = self._entry(self.lf2, "Масса ВВ всего, кг", 0)
        self.e_nsh = self._entry(self.lf2, "Количество шпуров", 1)
        self.e_glub = self._entry(self.lf2, "Глубина шпура, м", 2)
        self.e_nak = self._entry(self.lf2, "Наклон шпуров, °", 3)
        self.var_visota = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            self.lf2,
            text="Высота забоя свыше 2,0 м (K времени = 1,43 — Сб. № 89, табл. 3.16)",
            variable=self.var_visota,
        ).grid(row=4, column=0, columnspan=2, sticky="w", padx=4, pady=2)

        ttk.Button(root, text="РАССЧИТАТЬ", command=self.on_calc).pack(pady=6)
        ttk.Button(root, text="Сохранить отчёт (Word)", command=self.on_save).pack(
            pady=(0, 6)
        )
        self.last_rep = None  # последний успешный расчёт (структура для docx)
        self.txt = tk.Text(root, height=34, font=("Consolas", 10))
        self.txt.pack(fill="both", expand=True, padx=8, pady=(0, 8))

    def _entry(self, frame, label, row):
        ttk.Label(frame, text=label).grid(row=row, column=0, sticky="w", padx=4, pady=2)
        e = ttk.Entry(frame, width=14)
        e.grid(row=row, column=1, sticky="w", pady=2)
        return e

    def add_row(self):
        r = len(self.rows) + 1
        e1 = ttk.Entry(self.lf1, width=12)
        e2 = ttk.Entry(self.lf1, width=12)
        e1.grid(row=r, column=0, pady=2)
        e2.grid(row=r, column=1, pady=2)
        self.rows.append((e1, e2))
        if hasattr(self, "btn"):
            self.btn.grid_configure(row=r + 1)
        else:
            self.btn = ttk.Button(self.lf1, text="+ участок", command=self.add_row)
            self.btn.grid(row=r + 1, column=0, pady=4)

    def _num(self, e):
        return float(e.get().strip().replace(",", "."))

    def on_calc(self):
        try:
            uch = []
            for e1, e2 in self.rows:
                s1, s2 = e1.get().strip(), e2.get().strip()
                if not s1 and not s2:
                    continue
                if not s1 or not s2:
                    raise ValueError("в маршруте заполнены не все поля (длина и угол)")
                uch.append((self._num(e1), self._num(e2)))
            for e, name in (
                (self.e_vv, "масса ВВ всего, кг"),
                (self.e_nsh, "количество шпуров"),
                (self.e_glub, "глубина шпура, м"),
                (self.e_nak, "наклон шпуров, °"),
            ):
                if not e.get().strip():
                    raise ValueError(f"не заполнено: {name}")
            rep, data = rasschet(
                uch,
                self._num(self.e_vv),
                self._num(self.e_nsh),
                self._num(self.e_glub),
                self._num(self.e_nak),
                visota=self.var_visota.get(),
            )
            self.last_rep = data  # запомнили структуру для кнопки Word
        except ValueError as ex:
            rep = f"ОШИБКА: {ex}"
        except Exception as ex:
            rep = f"ОШИБКА: {ex}"
        self.txt.delete("1.0", "end")
        self.txt.insert("1.0", rep)

    def on_save(self):
        if self.last_rep is None:
            messagebox.showinfo("Отчёт", "Сначала выполните расчёт.")
            return
        put = "otchet_vzryv_" + datetime.now().strftime("%Y%m%d_%H%M") + ".docx"
        try:
            sohranit_docx(put, self.last_rep)
            messagebox.showinfo("Отчёт", f"Сохранено: {put}")
        except Exception as ex:
            messagebox.showerror("Отчёт", f"Ошибка сохранения: {ex}")


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
