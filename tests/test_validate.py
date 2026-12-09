from datetime import datetime, timedelta

from app.validate import Reading, calc_checksum, validate, POLL_MINUTES

NOW = datetime(2026, 12, 7, 12, 0, 0)


def make(value=100.0, power=1.5, ts=datetime(2026, 12, 7, 10, 0, 0), bad_sum=False):
    cs = calc_checksum("M001", ts, value, power)
    return Reading("M001", ts, value, power, cs + 1 if bad_sum else cs)


def test_valid_reading_accepted():
    assert validate(make(), None, NOW) == []


def test_value_below_zero():
    assert any(r.startswith("range") for r in validate(make(value=-1), None, NOW))


def test_power_upper_bound():
    assert validate(make(power=100.0), None, NOW) == []
    assert any(r.startswith("range") for r in validate(make(power=100.1), None, NOW))


def test_correct_checksum():
    assert validate(make(), None, NOW) == []


def test_wrong_checksum():
    assert any(r.startswith("checksum") for r in validate(make(bad_sum=True), None, NOW))


def test_future_timestamp():
    r = make(ts=NOW + timedelta(hours=1))
    assert any(x.startswith("time") for x in validate(r, None, NOW))


def test_time_goes_backwards():
    prev = datetime(2026, 12, 7, 10, 0, 0)
    r = make(ts=prev - timedelta(minutes=POLL_MINUTES))
    assert any(x.startswith("time") for x in validate(r, prev, NOW))


def test_interval_matches_poll_period():
    prev = datetime(2026, 12, 7, 9, 30, 0)
    assert validate(make(ts=prev + timedelta(minutes=POLL_MINUTES)), prev, NOW) == []
    assert any(x.startswith("time") for x in validate(make(ts=prev + timedelta(minutes=7)), prev, NOW))
