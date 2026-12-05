"""Whole-ruble prices that meet the requested margin."""
from decimal import Decimal, ROUND_CEILING


def price_at_margin(cost, logistics, commission, acquiring, margin):
    cost, logistics, commission, acquiring, margin = (
        Decimal(str(value)) for value in (cost, logistics, commission, acquiring, margin)
    )
    share = 1 - commission - acquiring - margin
    if cost <= 0 or share <= 0:
        return None
    return int(((cost + logistics) / share).to_integral_value(rounding=ROUND_CEILING))
