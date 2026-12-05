"""Generate the editable six-month RE:PRO scenario workbook."""
import argparse
from math import ceil, exp
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell

from regression_audit import compare_brand_baselines, fit, load_source


PRODUCTS = [
    ("MOUSSE CUP", 119.99, 40.26, "рикотта мусс; белковый перекус"),
    ("MOUSSE GO", 89.99, 31.06, "белковый перекус на ходу; протеиновый мусс"),
    ("DIP", 109.99, 36.12, "дип из рикотты; сырный дип"),
    ("DESSERT", 119.99, 37.40, "десерт из рикотты; белковый десерт"),
    ("BALANCE", 89.99, 26.66, "высокобелковый йогурт; белковый кисломолочный напиток"),
    ("CLEAR", 129.99, 27.81, "прозрачный протеиновый напиток; сывороточный напиток"),
]
MONTHS = [f"2027-{number:02d}" for number in range(1, 7)]
CENTRAL_REGIONS = ("Воронежская область", "Москва", "Новосибирская область")
DETAIL_HEADERS = [
    "№ варианта", "Регион", "SKU", "Месяц", "№ месяца", "База Q21", "Разгон", "Медиа, ₽",
    "Охват, чел.", "Новые запросы от медиа", "Медиа с остатком", "Запросы от полки",
    "Прирост Q21", "Q21 с запуском", "Прирост Q21, %", "Продажи от полки",
    "Продажи от медиа", "Продажи, шт.", "Вклад/шт. после замещения", "Вклад после медиа, ₽",
]


def build(source_file, output_file):
    original, history, brand_rows = load_source(source_file)
    series = {name: values[15:21] for name, values in brand_rows.values()}
    assert len(series) == 81 and all(region in series for region in CENTRAL_REGIONS)
    workbook = xlsxwriter.Workbook(output_file)
    workbook.set_calc_mode("auto")
    default = {"font_name": "Times New Roman", "font_size": 11}
    head = workbook.add_format(default | {"bold": True, "bg_color": "#173650", "font_color": "#FFFFFF", "text_wrap": True, "valign": "vcenter"})
    basic = workbook.add_format(default)
    editable = workbook.add_format(default | {"bg_color": "#FFF1C7"})
    percent = workbook.add_format(default | {"num_format": "0.0%"})
    input_percent = workbook.add_format(default | {"bg_color": "#FFF1C7", "num_format": "0.0%"})
    number = workbook.add_format(default | {"num_format": "#,##0.00"})
    ratio = workbook.add_format(default | {"num_format": "0.0000"})
    scientific = workbook.add_format(default | {"num_format": "0.00E+00"})

    def sheet(title, headers, widths, height=39):
        tab = workbook.add_worksheet(title)
        tab.set_row(0, height, head)
        tab.write_row(0, 0, headers, head)
        for i, width in enumerate(widths):
            tab.set_column(i, i, width, basic)
        tab.freeze_panes(1, 0)
        return tab

    guide = sheet("Старт", ["Параметр", "Значение", "Как использовать"], [27, 24, 110])
    guide.write_row(1, 0, ["Сценарий", "Базовый", "Меняйте режим, чтобы проверить чувствительность. Коэффициенты ниже иллюстративные."], basic)
    guide.write(1, 1, "Базовый", editable)
    guide.data_validation("B2", {"validate": "list", "source": ["Низкий", "Базовый", "Высокий"]})
    guide.write_row(2, 0, ["Вариант на графике", 1, "Введите номер из листа Ввод. График сравнивает сезонную базу Q21 с запуском."], basic)
    guide.write(2, 1, 1, editable)
    guide.data_validation("B3", {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 18})
    guide.write_row(4, 0, ["Режим", "Множитель поиска", "Множитель продаж"], head)
    for row, values in enumerate([("Низкий", 0.6, 0.6), ("Базовый", 1, 1), ("Высокий", 1.4, 1.4)], 5):
        guide.write(row, 0, values[0], basic)
        guide.write_row(row, 1, values[1:], editable)
    for row, values in enumerate([
        ("1. Ввод", "Один вариант — один SKU в регионе. Выберите месяц старта в диапазоне январь–июнь 2027."),
        ("2. Месяцы", "Q21 — общий запрос «эконива». База — тот же месяц 2026 года. Поиск считается отдельно от продаж."),
        ("3. Итоги", "Сравнивайте вклад после продвижения, замещения и фиксированных затрат при одинаковых условиях."),
        ("4. Решение", "Замените ДЕМО на данные пилота. Сценарии SKU сравниваются по очереди. Эффекты при совместном запуске не складывайте."),
        ("Каналы", "Органика полки и платный охват должны оцениваться как отдельные приращения. Медиа не включены в органическую скорость."),
        ("Горизонт", "Для другого окна замените месяцы и сезонные значения вручную на листах Месяцы и База Q21."),
        ("Покрытие", "Выбор региона ограничен 81 рядом из Wordstat. Введите свои активные точки, бюджет и аудиторию."),
        ("Экономика", "CM взят из PDF команды при модельных списаниях. Доп. ₽/шт. задаются на проданную упаковку без повторного учёта."),
    ], 9):
        guide.write(row, 0, values[0], basic)
        guide.merge_range(row, 1, row, 2, values[1], basic)

    summary = sheet("Итоги", [
        "№", "Регион", "SKU", "Данные", "База Q21", "Прирост Q21", "Прирост Q21, %",
        "Продажи, шт.", "Медиа, ₽", "Фикс., ₽", "Вклад/шт. после замещения",
        "Вклад SKU за 6 мес., ₽", "Безубыточность, шт.", "Место в регионе",
    ], [7, 28, 17, 15, 15, 16, 15, 15, 15, 15, 19, 20, 18, 16])
    trend = sheet("График", ["Месяц", "Без запуска", "С запуском"], [16, 18, 18])
    inputs = sheet("Ввод", [
        "№", "Регион", "SKU", "Активные точки", "Наличие", "Орг. шт. / точку / неделю",
        "Орг. запросы Q21 / точку / месяц", "Медиа ₽ / месяц", "Месяцы с медиа", "CPM, ₽",
        "Предельный охват / месяц", "Запросы Q21 / 1000 охваченных", "Доп. шт. / новый запрос от медиа",
        "Разгон, мес.", "Остаток поиска в след. мес.", "Доля замещения",
        "Потерянный вклад / замещённую шт., ₽", "Доп. затраты / проданную шт., ₽",
        "Фикс. запуск, ₽", "CM SKU из PDF, ₽", "Источник входных данных", "Месяц запуска (1–6)",
    ], [7, 28, 17, 13, 12, 19, 21, 15, 13, 12, 20, 20, 20, 13, 19, 14, 23, 24, 17, 18, 28, 17], 55)
    monthly = sheet("Месяцы", DETAIL_HEADERS, [9, 28, 17, 12, 10, 14, 12, 14, 15, 17, 18, 16, 14, 15, 15, 16, 16, 15, 20, 19])
    basis = sheet("База Q21", ["Регион", *MONTHS], [28, 16, 16, 16, 16, 16, 16])
    for row, (region, values) in enumerate(sorted(series.items()), 1):
        basis.write_row(row, 0, [region, *(int(value) for value in values)], basic)
    basis.autofilter("A1:G82")
    workbook.define_name("Regions", "='База Q21'!$A$2:$A$82")

    catalog = sheet("SKU", ["SKU", "Полка, ₽", "CM за прод. шт., ₽", "Кандидаты фраз для нового замера"], [18, 16, 21, 75])
    for row, (sku, price, margin, phrases) in enumerate(PRODUCTS, 1):
        catalog.write_row(row, 0, [sku, price, margin, phrases], basic)
    workbook.define_name("Products", "='SKU'!$A$2:$A$7")
    catalog.write(8, 0, "REPRO_Unit_Economics_Updated.pdf, стр. 4. CM из PDF уже включает модельные списания и бонус сети.", basic)

    audit = sheet("F-тест", ["Спецификация", "n", "R²", "R² скорр.", "F общий", "df1", "df2", "p", "F кластерный", "df2 класт.", "p класт."],
                  [27, 12, 13, 13, 14, 10, 10, 16, 16, 14, 16])
    fits = [fit(history, original[7][2:11]), fit([row for row in history if row[3] < "2026-06"], original[6][2:11])]
    for row, (label, fit_result) in enumerate(zip(("10.2025–09.2026", "10.2025–05.2026"), fits), 1):
        f, df1, df2, p = fit_result["overall"]
        robust, _, cluster_df, cluster_p = fit_result["cluster_overall"]
        audit.write_row(row, 0, [label, fit_result["n"]], basic)
        audit.write_row(row, 2, [float(fit_result["r_squared"]), float(fit_result["adjusted_r_squared"])], ratio)
        audit.write_row(row, 4, [float(f), df1, df2], number)
        if p == 0:
            audit.write(row, 7, "<1E-300", basic)
        else:
            audit.write_number(row, 7, float(p), scientific)
        audit.write_row(row, 8, [float(robust), cluster_df], number)
        audit.write_number(row, 10, float(cluster_p), scientific)
    audit.write(4, 0, "Цель МНК: LN(1 + Q22). Кластеры: 81 регион. Частичный F-тест и ограничения описаны в README.", basic)
    baselines = compare_brand_baselines(brand_rows)
    audit.write_row(6, 0, ["WAPE на тесте", "Сезон", "Альтернатива", "Альтернатива"], head)
    audit.write_row(7, 0, ["Q22 молоко эконива", 0.3045557617, 0.4945584815, "Регрессия"], basic)
    audit.write_row(8, 0, ["Q21 эконива", float(baselines["seasonal"]), float(baselines["seasonal_times_growth"]), "Сезон × темп г/г"], basic)
    for row in (7, 8):
        audit.write_number(row, 1, (0.3045557617, float(baselines["seasonal"]))[row - 7], percent)
        audit.write_number(row, 2, (0.4945584815, float(baselines["seasonal_times_growth"]))[row - 7], percent)

    alternatives = [(region, sku, margin) for region in CENTRAL_REGIONS for sku, _, margin, _ in PRODUCTS]
    inputs.data_validation("B2:B19", {"validate": "list", "source": "=Regions"})
    inputs.data_validation("C2:C19", {"validate": "list", "source": "=Products"})
    for col in ("E", "O", "P"):
        inputs.data_validation(f"{col}2:{col}19", {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 1})
    inputs.data_validation("I2:I19", {"validate": "integer", "criteria": "between", "minimum": 0, "maximum": 6})
    inputs.data_validation("V2:V19", {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 6})
    for col in ("D", "F", "G", "H", "J", "K", "L", "M", "N", "Q", "R", "S"):
        inputs.data_validation(f"{col}2:{col}19", {"validate": "decimal", "criteria": ">=", "value": 0})

    def formula(tab, r, c, expression, value, style=number):
        tab.write_formula(r, c, expression, style, value)

    first_trend = []
    demo_margins = sorted((margin for _, _, margin, _ in PRODUCTS), reverse=True)
    for row, (region, sku, margin) in enumerate(alternatives, 1):
        rr = row + 1

        def entry(column):
            return f"'Ввод'!${column}${rr}"

        stores, stock, velocity, retail, media, media_months, cpm, audience = 100, .95, 25, .6, 50_000, 3, 250, 250_000
        search_rate, media_units, ramp, decay, cann, lost_cm, extra, fixed = 4, .25, 2, .30, .15, 20, 0, 200_000
        inputs.write_number(row, 0, row, basic)
        inputs.write_row(row, 1, [region, sku, stores, stock, velocity, retail, media, media_months, cpm, audience, search_rate, media_units, ramp, decay, cann, lost_cm, extra, fixed], editable)
        for col, value in [(4, stock), (14, decay), (15, cann)]:
            inputs.write_number(row, col, value, input_percent)
        inputs.write_string(row, 20, "ДЕМО", editable)
        inputs.write_number(row, 21, 1, editable)
        formula(inputs, row, 19, f"=VLOOKUP(C{rr},SKU!$A$2:$C$7,3,FALSE)", margin)

        previous_media_search = 0
        search_delta, units, spend_total, total, base_total = 0, 0, 0, 0, 0
        start = (row - 1) * 6 + 2
        for month, base in enumerate(series[region], 1):
            mrow = start + month - 2
            mr = mrow + 1
            prev = mr - 1
            ramp_factor = min(1, month / ramp)
            spend = media if month <= media_months else 0
            reach = audience * (1 - exp(-1000 * spend / (cpm * audience)))
            from_media = reach * search_rate / 1000
            from_media_with_carry = from_media + decay * previous_media_search
            from_shelf = stores * stock * ramp_factor * retail
            uplift = from_media_with_carry + from_shelf
            organic_units = stores * stock * velocity * (52 / 12) * ramp_factor
            extra_units = from_media * media_units * stock
            sales = organic_units + extra_units
            cm = margin - extra - cann * lost_cm
            cash = sales * cm - spend
            search_delta += uplift
            base_total += base
            units += sales
            spend_total += spend
            total += cash
            previous_media_search = from_media_with_carry
            if row == 1:
                first_trend.append((base, base + uplift))

            monthly.write_number(mrow, 0, row, basic)
            formula(monthly, mrow, 1, f"={entry('B')}", region, basic)
            formula(monthly, mrow, 2, f"={entry('C')}", sku, basic)
            monthly.write_string(mrow, 3, MONTHS[month - 1], basic)
            monthly.write_number(mrow, 4, month, basic)
            formula(monthly, mrow, 5, f"=INDEX('База Q21'!$B$2:$G$82,MATCH(B{mr},'База Q21'!$A$2:$A$82,0),MATCH(D{mr},'База Q21'!$B$1:$G$1,0))", float(base))
            formula(monthly, mrow, 6, f"=IF(E{mr}<{entry('V')},0,IF({entry('N')}=0,1,MIN(1,(E{mr}-{entry('V')}+1)/{entry('N')})))", ramp_factor, percent)
            formula(monthly, mrow, 7, f"=IF(AND(E{mr}>={entry('V')},E{mr}<{entry('V')}+{entry('I')}),{entry('H')},0)", spend)
            formula(monthly, mrow, 8, f"=IF(H{mr}=0,0,IF(OR({entry('J')}<=0,{entry('K')}<=0),NA(),{entry('K')}*(1-EXP(-1000*H{mr}/({entry('J')}*{entry('K')})))))", reach)
            search_mult = "VLOOKUP('Старт'!$B$2,'Старт'!$A$6:$C$8,2,FALSE)"
            sales_mult = "VLOOKUP('Старт'!$B$2,'Старт'!$A$6:$C$8,3,FALSE)"
            formula(monthly, mrow, 9, f"=I{mr}*{entry('L')}/1000*{search_mult}", from_media)
            carry_formula = f"=J{mr}" if month == 1 else f"=J{mr}+K{prev}*{entry('O')}"
            formula(monthly, mrow, 10, carry_formula, from_media_with_carry)
            formula(monthly, mrow, 11, f"={entry('D')}*{entry('E')}*G{mr}*{entry('G')}*{search_mult}", from_shelf)
            formula(monthly, mrow, 12, f"=K{mr}+L{mr}", uplift)
            formula(monthly, mrow, 13, f"=F{mr}+M{mr}", float(base + uplift))
            formula(monthly, mrow, 14, f'=IF(F{mr}=0,"",M{mr}/F{mr})', uplift / base if base else "", percent)
            formula(monthly, mrow, 15, f"={entry('D')}*{entry('E')}*{entry('F')}*52/12*G{mr}*{sales_mult}", organic_units)
            formula(monthly, mrow, 16, f"=IF({entry('D')}>0,J{mr}*{entry('M')}*{entry('E')},0)", extra_units)
            formula(monthly, mrow, 17, f"=P{mr}+Q{mr}", sales)
            formula(monthly, mrow, 18, f"={entry('T')}-{entry('R')}-{entry('P')}*{entry('Q')}", cm)
            formula(monthly, mrow, 19, f"=R{mr}*S{mr}-H{mr}", cash)

        for col, letter, value in [(0, "A", row), (1, "B", region), (2, "C", sku), (3, "U", "ДЕМО")]:
            formula(summary, row, col, f"='Ввод'!{letter}{rr}", value, basic)
        for col, letter, value in [(4, "F", base_total), (5, "M", search_delta), (7, "R", units), (8, "H", spend_total)]:
            formula(summary, row, col, f"=SUM('Месяцы'!{letter}{start}:{letter}{start + 5})", float(value))
        formula(summary, row, 6, f'=IF(E{rr}=0,"",F{rr}/E{rr})', float(search_delta / base_total) if base_total else "", percent)
        formula(summary, row, 9, f"='Ввод'!S{rr}", fixed)
        formula(summary, row, 10, f"='Месяцы'!S{start}", cm)
        formula(summary, row, 11, f"=SUM('Месяцы'!T{start}:T{start+5})-J{rr}", total - fixed)
        formula(summary, row, 12, f'=IF(K{rr}<=0,"",ROUNDUP((I{rr}+J{rr})/K{rr},0))', ceil((spend_total + fixed) / cm))

        formula(summary, row, 13, f'=1+COUNTIFS($B$2:$B$19,B{rr},$L$2:$L$19,">"&L{rr})', demo_margins.index(margin) + 1, basic)

    summary.autofilter("A1:N19")
    inputs.autofilter("A1:V19")
    monthly.autofilter("A1:T109")
    for idx, (base, with_launch) in enumerate(first_trend, 1):
        for c, source_col, value in [(0, "D", MONTHS[idx - 1]), (1, "F", float(base)), (2, "N", float(with_launch))]:
            end = xl_rowcol_to_cell(108, ord(source_col) - ord("A"), True, True)
            formula(trend, idx, c, f"=INDEX('Месяцы'!${source_col}$2:{end},('Старт'!$B$3-1)*6+ROW()-1)", value, basic if c == 0 else number)
    chart = workbook.add_chart({"type": "line"})
    for col, color in [(1, "#76889A"), (2, "#116E65")]:
        chart.add_series({"name": ["График", 0, col], "categories": ["График", 1, 0, 6, 0],
                          "values": ["График", 1, col, 6, col], "line": {"color": color, "width": 2.25}})
    chart.set_title({"name": "Поисковый тренд по выбранному варианту"})
    chart.set_y_axis({"name": "Запросы «эконива» в месяц", "min": 0})
    chart.set_legend({"position": "bottom"})
    trend.insert_chart("E2", chart)
    workbook.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", help="Path to EkoNiva_Regional_Priorities_2026.xlsx")
    parser.add_argument("--output", type=Path, default=Path(__file__).with_name("repro-launch-scenarios.xlsx"))
    args = parser.parse_args()
    build(args.source, args.output)
