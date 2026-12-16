"""Completed-sale timing proxy for an exact condition and marketplace."""

import numpy as np


def resale_timing(sold, settings):
    """Use only completed observations. Same-day sales count as one day."""
    count = len(sold)
    if count < settings["minimum_timing_sales"]:
        return None, None, None
    durations = np.maximum(1, (sold["sale_date"] - sold["listing_date"]).dt.days.to_numpy())
    median = float(np.median(durations))
    if count < settings["minimum_range_sales"]:
        return median, None, None
    low, high = np.quantile(durations, [0.25, 0.75])
    return median, float(low), float(high)
