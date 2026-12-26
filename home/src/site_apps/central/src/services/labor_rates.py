"""중앙지사 직급별 기준급여 전환. 별도 지정한 단가는 유지한다."""

PREVIOUS = {
    "이사": 55250000, "부장": 55250000, "차장": 47670000, "과장": 41170000,
    "대리": 37920000, "계장": 34670000, "주임": 31420000, "기사": 29250000,
}
STANDARD = {rank: annual * 105 // 100 for rank, annual in PREVIOUS.items()}


def current_salaries(salaries):
    rates = dict(salaries)
    for rank, old in PREVIOUS.items():
        previous = str(rates.get(rank, "")).replace(",", "").strip()
        if not previous or previous.removesuffix(".0") == str(old):
            rates[rank] = STANDARD[rank]
    return rates


def current_daily_rate(rank, price, salaries):
    if rank in PREVIOUS and round(price) == round(PREVIOUS[rank] / 240):
        return float(salaries.get(rank, STANDARD[rank])) / 240
    return price
