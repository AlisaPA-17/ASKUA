"""Правила проверки показаний АСКУЭ."""
import math
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Dict, List, Optional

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


def _finite(*values: float) -> bool:
    return all(math.isfinite(v) for v in values)


def calc_checksum(meter_id: str, ts: datetime, value_kwh: float, power_kw: float) -> int:
    """Контрольная сумма записи (учебный вариант: сумма по полям по модулю 65536).
    Значения должны быть конечными числами (inf и nan проверяются раньше, в check_range)."""
    s = sum(ord(c) for c in meter_id)
    s += int(round(value_kwh * 100))
    s += int(round(power_kw * 100))
    s += int(ts.strftime("%Y%m%d%H%M%S"))
    return s % 65536


def check_range(r: Reading, prev_value: Optional[float] = None) -> Optional[str]:
    """Диапазон значений; если известно предыдущее показание, оно не должно уменьшаться."""
    if not _finite(r.value_kwh, r.power_kw):
        return "range: значение не является конечным числом (inf/nan)"
    if not (VALUE_MIN <= r.value_kwh <= VALUE_MAX):
        return "range: показание вне диапазона"
    if not (POWER_MIN <= r.power_kw <= POWER_MAX):
        return "range: мощность вне диапазона"
    if prev_value is not None and r.value_kwh < prev_value:
        return f"range: показание уменьшилось (было {prev_value:g}, стало {r.value_kwh:g})"
    return None


def check_checksum(r: Reading) -> Optional[str]:
    if not _finite(r.value_kwh, r.power_kw):
        return "checksum: контрольную сумму нельзя вычислить (inf/nan)"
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


def run_checks(r: Reading, prev_ts: Optional[datetime] = None, now: Optional[datetime] = None,
               prev_value: Optional[float] = None) -> Dict[str, Optional[str]]:
    """Результат каждой проверки: причина отказа или None, если проверка пройдена.
    Показание сравнивается с предыдущим только для записи новее предыдущей: для более старой
    записи сработает проверка времени."""
    if prev_ts is not None and r.ts <= prev_ts:
        prev_value = None
    return {
        "range": check_range(r, prev_value),
        "checksum": check_checksum(r),
        "time": check_time(r, prev_ts, now),
    }


def validate(r: Reading, prev_ts: Optional[datetime] = None, now: Optional[datetime] = None,
             prev_value: Optional[float] = None) -> List[str]:
    """Список причин отказа; пустой список = запись принята."""
    return [x for x in run_checks(r, prev_ts, now, prev_value).values() if x]
