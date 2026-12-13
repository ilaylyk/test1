"""The speech for the defence of the business plan before УП «МИНГАЗ»: two pages to read aloud, detailed on the plan.

Like the text of sections 2–6 of the plan (plan_text.py) every figure is read from the recalculated model, so the speech
follows the tables when they change. «⟦…⟧» marks the figures the renderer sets in bold (scripts/docx/speech.js).
The result: the title, the subtitle, the reading time and the blocks {"h": heading, "parts": [paragraphs]}.
"""
import re

from .justify import HC_FORM_2027, TEP
from .plan_text import (BAL, FP, INT, KRM, ONE, P54, R75, S68, T28, T29, TWO, Model, hd, men, n, num, pc, rus, share)

OPEN, CLOSE = "\u27e6", "\u27e7"  # the bold figures: ⟦17 775⟧
WORDS_PER_MINUTE = 110  # a formal text with figures, read aloud
LIMIT_WORDS = 800  # two pages of 12 pt with the figures in bold
NBSP = "\u00a0"
UNIT = re.compile(r"(?<=[0-9\u27e7]) (?=(?:тыс\. руб\.|т к\. е\.|руб/т|тыс\.|руб\.|ц/га|кг|га|г|т|%))")  # a figure and its unit

TITLE = "Бизнес-план филиала «Бубны» на 2027 год"


def b(value):
    return f"{OPEN}{value}{CLOSE}"


def glue(text):
    """A figure keeps its unit on the same line: «8 808 т», «94 тыс. руб.» (it is read out as one figure)."""
    glued = UNIT.sub(NBSP, text).replace("тыс. руб.", f"тыс.{NBSP}руб.").replace("т к. е.", f"т{NBSP}к.{NBSP}е.")
    return glued.replace(f"руб.{CLOSE}.", f"руб.{CLOSE}").replace("руб..", "руб.")  # one period ends the sentence


def speech(wb):
    """The speech from the recalculated workbook."""
    M = Model(wb)
    S = lambda row, col="E": M(S68, row, col)  # noqa: E731  form 6.8: the estimate of 2026 (D) and the plan of 2027 (E)
    J = M.justified
    B = lambda label: J(label, 16)  # noqa: E731  the block «Б. Выполнение бизнес-плана 2026 года»: the plan and the estimate
    tr = lambda x: f"{n(x, INT)} тыс. руб."  # noqa: E731
    tr1 = lambda x: f"{n(x, ONE)} тыс. руб."  # noqa: E731
    pct = lambda x: f"{n(x, ONE)} %"  # noqa: E731
    # form 6.8: the estimate of 2026 and the plan of 2027
    rev26, rev27 = S(43, "D"), S(43)
    cost26, cost27 = S(46, "D"), S(46)
    prof26, prof27 = S(47, "D"), S(47)
    net26, net27 = S(50, "D"), S(50)
    herd26, herd27 = round(S(6, "D")), round(S(6))
    milk26, milk27 = S(8, "D"), S(8)
    yield26, yield27 = S(9, "D"), S(9)
    sold26, sold27 = S(14, "D"), S(14)
    gain26, gain27 = S(12, "D"), S(12)
    adg26, adg27 = S(13, "D"), S(13)
    meat26, meat27 = S(15, "D"), S(15)
    grains26, grains27 = S(17, "D"), S(17)
    soya26, soya27 = S(19, "D"), S(19)
    corn26, corn27 = S(21, "D"), S(21)
    threshed26, threshed27 = S(30, "D"), S(30)
    vp26, vp27 = S(40, "D"), S(40)
    hc26, hc27 = S(51, "D"), S(51)
    wage26, wage27 = S(52, "D"), S(52)
    va26, va27 = S(60, "D"), S(60)
    # the justification sheet: the fulfilment of the plan of 2026 and the justified rows
    plan_rev, est_rev = B("Всего выручка")[:2]
    cr_plan, cr_est = B("Растениеводство — выручка")[:2]
    ros26, ros27 = J("Рентабельность продаж")[:2]
    loss26 = J("Убыток от мяса КРС")[0]
    commodity26, commodity27 = J("товарность — доля продажи в надое")[:2]
    costs26, costs27 = J("Затраты на производство")[:2]
    mat26, mat27 = J("Материальные затраты")[:2]
    inv = J("Инвестиции в основной капитал, с НДС")[1]
    inv_own = J("в т. ч. собственные источники (амортизация)")[1]
    inv_other = J("в т. ч. прочие источники (средства УП «МИНГАЗ»)")[1]
    # the financial plan, the sales plan, the balance, the programmes
    crops = (M(FP, 5, "F"), M(FP, 5, "G"))  # profit and profitability of sales of the industry
    milk = (M(FP, 21, "F"), M(FP, 21, "G"))
    rapeseed_profit = M(FP, 13, "F")
    loss27 = -M(FP, 22, "F")
    milk_delta, meat_delta = M(R75, 19, "U") - M(R75, 19, "F"), M(R75, 20, "U") - M(R75, 20, "F")
    crop_delta = M(R75, 7, "U") - M(R75, 7, "F")  # the revenue of the crop industry: the plan against the estimate
    transfers, returned = M(BAL, 34, "E"), M(BAL, 58, "E")
    subsidies26, subsidies27 = M(P54, 14, "D"), M(P54, 14, "E")
    feed_need, feed_cover = M(KRM, 46, "C"), M(T29, 21, "J")
    feed_milk26, feed_milk27 = M(T28, 6, "D"), M(T28, 6, "E")
    price = lambda row: M(R75, row, "T")  # noqa: E731  the price of a tonne without VAT of the sales plan
    rp26, rp27 = S(53, "D"), S(53)  # the revenue per a worker
    rec, pay = J("Дебиторская задолженность на конец года")[1], J("Кредиторская задолженность на конец года")[1]
    assert net27 - subsidies27 < 0, "the plan does not need the subsidies: the speech says it does"

    crop_word = "снижается" if crop_delta < 0 else "растёт"
    blocks = [
        {"h": "1. Вступление", "parts": [
            "Уважаемые коллеги! Филиал «Бубны» представляет бизнес-план на 2027 год. Основа расчёта — оценка исполнения "
            "2026 года и показатели формы производственных и финансово-экономических показателей на 2027 год. План сведён "
            "полностью: от производственной программы и себестоимости по видам продукции до финансового плана и баланса "
            "доходов и расходов по месяцам."]},
        {"h": "2. Точка отсчёта — оценка 2026 года", "parts": [
            f"По оценке 2026 года выручка филиала — {b(tr(rev26))}, прибыль от реализации — {b(tr(prof26))}, рентабельность "
            f"продаж — {b(pct(ros26))}, чистая прибыль — {b(tr(net26))}. Надой — {n(milk26, INT)} т при удое {n(yield26, INT)} кг, "
            f"продажа молока — {n(sold26, INT)} т, поголовье на конец года — {num(herd26)} {hd(herd26)}.",
            f"План 2026 года по выручке выполнен на {share(est_rev, plan_rev)} %: недобор {tr(plan_rev - est_rev)} — целиком "
            f"животноводство (недостаток надоя и привеса), растениеводство перевыполнено на {tr(cr_est - cr_plan)} благодаря "
            f"рекордному урожаю рапса. Затраты снижались медленнее выручки — отсюда низкая рентабельность."]},
        {"h": "3. Производство в 2027 году", "parts": [
            f"Валовая продукция в сопоставимых ценах — {b(tr1(vp27))}, {pc(vp26, vp27)} % к оценке.",
            f"Животноводство. Поголовье на конец года — {num(herd27)} {hd(herd27)}, на {num(herd27 - herd26)} больше; коров — "
            f"{n(S(7), INT)}, без изменения. Надой — {b(n(milk27, INT))} т ({pc(milk26, milk27)} %), удой — {b(n(round(yield27), INT))} кг "
            f"({pc(yield26, yield27)} %). Результат получаем только за счёт продуктивности: полнорационное кормление по типовым "
            f"рационам, сенажные траншеи ТФ «Поня» — с января 2027 года. Продажа молока — {n(sold27, INT)} т "
            f"({pc(sold26, sold27)} %), товарность — {n(commodity27, ONE)} % (в 2026 году — {n(commodity26, ONE)} %). Валовой "
            f"привес — {num(gain27)} т ({pc(gain26, gain27)} %), среднесуточный привес — {n(adg27, INT)} г против {n(adg26, INT)} г, "
            f"реализация скота — {n(meat27, ONE)} т ({pc(meat26, meat27)} %).",
            f"Растениеводство. Посевы расширяются: зерновые — {n(grains27, INT)} га (+{n(grains27 - grains26, INT)}), кукуруза на "
            f"зерно — {n(corn27, INT)} га (+{n(corn27 - corn26, INT)}), соя — {n(soya27, INT)} га (+{n(soya27 - soya26, INT)}). "
            f"Намолочено {b(n(threshed27, INT))} т зерна ({pc(threshed26, threshed27)} %) при урожайности зерновых "
            f"{n(S(26), ONE)} ц/га; по рапсу ({n(S(18), INT)} га) урожайность взята на уровне средней за 2025–2026 годы — после "
            f"рекордного 2026 года. Корма: потребность — {n(feed_need, INT)} т к. е., обеспеченность — {n(feed_cover, INT)} % по всем "
            f"видам, расход кормов на 1 т молока снижается с {n(feed_milk26, TWO)} до {n(feed_milk27, TWO)} т к. е."]},
        {"h": "4. Финансовый результат", "parts": [
            f"Выручка — {b(tr1(rev27))} с НДС ({pc(rev26, rev27)} %). Прирост выручки дают молоко (плюс {tr1(milk_delta)}) и мясо "
            f"КРС (плюс {tr1(meat_delta)}); по растениеводству выручка {crop_word} на {n(abs(crop_delta), ONE)} тыс. руб. "
            f"(рапс после рекордного года). Себестоимость — {tr1(cost27)} ({pc(cost26, cost27)} %): затраты растут медленнее "
            f"выручки, поэтому прибыль от реализации — {b(tr1(prof27))} ({pc(prof26, prof27)} %), рентабельность продаж — "
            f"{b(pct(ros27))} против {pct(ros26)}. Цены реализации — без НДС: молоко — {n(price(19), INT)} руб. за тонну зачётного "
            f"веса, КРС — {n(price(20), INT)}, пшеница — {n(price(8), INT)}, рапс — {n(price(15), INT)} руб/т.",
            f"По отраслям: растениеводство — {n(crops[0], INT)} тыс. руб. прибыли ({n(crops[1], ONE)} %), в том числе рапс — "
            f"{n(rapeseed_profit, INT)} тыс. руб.; молоко — {n(milk[0], INT)} тыс. руб. ({n(milk[1], ONE)} %); мясо КРС — убыток "
            f"{n(loss27, INT)} тыс. руб., но он сокращается (в 2026 году — {n(abs(loss26), INT)} тыс. руб.).",
            f"Чистая прибыль — {b(tr(net27))}, в {n(net27 / net26, ONE)} раза выше оценки. Нарастающим итогом: I квартал — "
            f"{n(S(50, 'F'), ONE)}, I полугодие — {n(S(50, 'G'), ONE)}, 9 месяцев — {n(S(50, 'H'), ONE)} тыс. руб. — основной "
            f"результат приносит реализация урожая в третьем квартале."]},
        {"h": "5. Затраты и труд", "parts": [
            f"Затраты на производство — {b(tr1(costs27))} ({pc(costs26, costs27)} %), в том числе материальные — {tr1(mat27)} "
            f"({pc(mat26, mat27)} %). Численность — {n(hc27, INT)} {men(hc27)}, на {n(hc27 - hc26, INT)} больше: приём — сезонные работы "
            f"и инвестиционные проекты с отдачей с 2028 года. Выручка на одного работника — {b(n(rp27, ONE))} тыс. руб. "
            f"({pc(rp26, rp27)} %), добавленная стоимость на одного работника растёт до {n(va27, ONE)} тыс. руб. "
            f"({pc(va26, va27)} %). Среднемесячная зарплата — {b(n(wage27, INT))} руб. ({pc(wage26, wage27)} %)."]},
        {"h": "6. Деньги и инвестиции", "parts": [
            f"Инвестиции в основной капитал — {b(tr(inv))}, в том числе за счёт собственных источников {n(inv_own, INT)} тыс. руб., "
            f"средств УП «МИНГАЗ» — {n(inv_other, INT)} тыс. руб.; выход объектов на мощность — 2028 год.",
            f"Денежный поток филиала сезонный: с января по июнь расходы выше доходов — посевная и заготовка кормов идут раньше "
            f"поступлений от растениеводства; положительное сальдо — в июле–сентябре, с реализацией урожая. Перечисления УП «МИНГАЗ» — "
            f"{b(tr1(transfers))}, все до конца июня; за год возвращается {tr1(returned)}, остаток на конец года — ноль. В доходах "
            f"заложены государственные дотации и надбавки — {tr1(subsidies27)} (в 2026 году — {tr1(subsidies26)}). Кредитные "
            f"ресурсы не привлекаются; кредиторская задолженность на конец года — {n(pay, INT)} тыс. руб., дебиторская — "
            f"{n(rec, INT)} тыс. руб."]},
        {"h": "7. От чего зависит выполнение и что просим", "parts": [
            f"План опирается на три условия: продуктивность стада (удой {n(round(yield27), INT)} кг), государственные дотации и "
            f"надбавки ({tr(subsidies27)}: без них год заканчивается убытком) и сезонные перечисления УП «МИНГАЗ». Отсюда три "
            f"просьбы. Первая — утвердить бизнес-план: показатели формы на 2027 год в нём выдержаны, кроме двух строк — прибыль "
            f"животноводства (по расчёту {n(M(FP, 19, 'F'), INT)} тыс. руб., в форме {n(TEP['profit_liv'], INT)} — просим по расчёту) "
            f"и численность — {n(hc27, INT)} вместо {n(HC_FORM_2027, INT)} (форма «ТЭП (2)» — с этим изменением). "
            f"Вторая — подтвердить сезонные перечисления до {tr(transfers)} с возвратом к концу года. "
            f"Третья — содействовать в получении государственной поддержки в полном объёме. Готов ответить на вопросы."]},
    ]
    for block in blocks:  # «8 808 т», «94 тыс. руб.»: a figure and its unit are not split by the end of a line
        block["parts"] = [glue(part) for part in block["parts"]]
    parts = [part for block in blocks for part in block["parts"]]
    words = sum(len(part.replace(OPEN, "").replace(CLOSE, "").split()) for part in parts)
    assert words <= LIMIT_WORDS, f"the speech is {words} words: more than {LIMIT_WORDS} do not fit two pages"
    minutes = max(1, round(words / WORDS_PER_MINUTE))
    return {
        "title": TITLE,
        "subtitle": f"Речь для защиты перед руководством УП «МИНГАЗ»: около {minutes} {rus(minutes, 'минута', 'минуты', 'минут')}.",
        "note": "Цифры — из расчётов бизнес-плана (оценка 2026 → план 2027); суммы — в тыс. руб.",
        "words": words, "minutes": minutes, "blocks": blocks,
    }
