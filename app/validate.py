"""Правила проверки показаний АСКУЭ."""
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import List, Optional

VALUE_MIN, VALUE_MAX = 0.0, 1_000_000.0   # показание, кВт·ч
POWER_MIN, POWER_MAX = 0.0, 100.0         # мощность, кВт
POLL_MINUTES = 30                         # период опроса прибора


@dataclass
class Reading:
    meter_id: str
    ts: datetime
    value_kwh: float
    power_kw: float
    checksum: int


def calc_checksum(meter_id: str, ts: datetime, value_kwh: float, power_kw: float) -> int:
    """Контрольная сумма записи (учебный вариант: сумма по полям по модулю 65536)."""
    s = sum(ord(c) for c in meter_id)
    s += int(round(value_kwh * 100))
    s += int(round(power_kw * 100))
    s += int(ts.strftime("%Y%m%d%H%M%S"))
    return s % 65536


def check_range(r: Reading) -> Optional[str]:
    if not (VALUE_MIN <= r.value_kwh <= VALUE_MAX):
        return "range: показание вне диапазона"
    if not (POWER_MIN <= r.power_kw <= POWER_MAX):
        return "range: мощность вне диапазона"
    return None


def check_checksum(r: Reading) -> Optional[str]:
    if calc_checksum(r.meter_id, r.ts, r.value_kwh, r.power_kw) != r.checksum:
        return "checksum: контрольная сумма не совпадает"
    return None


def check_time(r: Reading, prev_ts: Optional[datetime], now: Optional[datetime] = None) -> Optional[str]:
    now = now or datetime.now()
    if r.ts > now:
        return "time: метка времени из будущего"
    if prev_ts is not None:
        if r.ts <= prev_ts:
            return "time: метка раньше или равна предыдущей"
        if (r.ts - prev_ts) % timedelta(minutes=POLL_MINUTES) != timedelta(0):
            return "time: интервал не соответствует периоду опроса"
    return None


def validate(r: Reading, prev_ts: Optional[datetime] = None, now: Optional[datetime] = None) -> List[str]:
    """Список причин отказа; пустой список = запись принята."""
    reasons = [check_range(r), check_checksum(r), check_time(r, prev_ts, now)]
    return [x for x in reasons if x]
