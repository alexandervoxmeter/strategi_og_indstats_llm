"""
Statistical analysis utilities for slide data.
Provides enhanced insights beyond basic max/min comparisons.
"""

from __future__ import annotations

from typing import List, Optional
from dataclasses import dataclass
import statistics


@dataclass
class StatisticalSummary:
    """Summary statistics for a data series."""
    mean: float
    median: float
    std_dev: float | None
    min_val: float
    max_val: float
    percentile_25: float | None
    percentile_75: float | None
    count: int


@dataclass
class TrendAnalysis:
    """Analysis of a time series trend."""
    direction: str  # "stigende", "faldende", "stabil", "volatil"
    strength: str  # "stærk", "moderat", "svag"
    rate_of_change: float  # Average change per period
    consistency: float  # 0-1, how consistent the trend is
    recent_acceleration: Optional[bool]  # True if accelerating, False if decelerating
    inflection_points: List[int]  # Indices where trend changes


def calculate_statistical_summary(values: List[float]) -> Optional[StatisticalSummary]:
    """Calculate comprehensive statistics for a list of values."""
    if not values or len(values) < 2:
        return None
    
    sorted_vals = sorted(values)
    n = len(values)
    
    return StatisticalSummary(
        mean=statistics.mean(values),
        median=statistics.median(values),
        std_dev=statistics.stdev(values) if n >= 2 else None,
        min_val=min(values),
        max_val=max(values),
        percentile_25=sorted_vals[n//4] if n >= 4 else None,
        percentile_75=sorted_vals[3*n//4] if n >= 4 else None,
        count=n
    )


def calculate_percentile_rank(value: float, all_values: List[float]) -> float:
    """Calculate what percentile a value falls into."""
    if not all_values:
        return 0.0
    sorted_vals = sorted(all_values)
    rank = sum(1 for v in sorted_vals if v <= value)
    return (rank / len(sorted_vals)) * 100


def compare_to_benchmark(value: float, benchmark: float, threshold: float = 0.05) -> str:
    """Compare a value to a benchmark and return descriptive text."""
    diff = value - benchmark
    diff_pct = (diff / benchmark * 100) if benchmark > 0 else 0
    
    if abs(diff_pct) < threshold * 100:
        return "lig med gennemsnit"
    elif diff > 0:
        return f"{abs(diff_pct):.1f}% over gennemsnit"
    else:
        return f"{abs(diff_pct):.1f}% under gennemsnit"


def analyze_trend(time_series: List[float]) -> Optional[TrendAnalysis]:
    """
    Analyze a time series for trends.
    
    Args:
        time_series: List of values in chronological order
    
    Returns:
        TrendAnalysis object with trend characteristics
    """
    if len(time_series) < 2:
        return None
    
    # Calculate overall direction
    first_half = time_series[:len(time_series)//2]
    second_half = time_series[len(time_series)//2:]
    
    first_avg = sum(first_half) / len(first_half)
    second_avg = sum(second_half) / len(second_half)
    
    overall_change = second_avg - first_avg
    
    # Determine direction - use more sophisticated logic for volatile data
    # Check if values are mostly stable (small variation)
    value_range = max(time_series) - min(time_series)
    if value_range < 2.0:  # Very small range - likely stable
        # Check if it's truly stable or just volatile around a mean
        mean_val = sum(time_series) / len(time_series)
        deviations = [abs(v - mean_val) for v in time_series]
        avg_deviation = sum(deviations) / len(deviations)
        if avg_deviation < 1.0:  # Low deviation - stable
            direction = "stabil"
        else:  # High deviation but small range - volatile
            direction = "volatil"
    elif abs(overall_change) < 0.5:  # Small overall change
        direction = "stabil"
    elif overall_change > 0:
        direction = "stigende"
    else:
        direction = "faldende"
    
    # Calculate rate of change (average change per period)
    changes = [time_series[i+1] - time_series[i] for i in range(len(time_series)-1)]
    rate_of_change = sum(changes) / len(changes) if changes else 0
    
    # Calculate consistency (how many periods follow the trend)
    if direction == "stigende":
        consistent_periods = sum(1 for c in changes if c > 0)
    elif direction == "faldende":
        consistent_periods = sum(1 for c in changes if c < 0)
    else:
        consistent_periods = sum(1 for c in changes if abs(c) < 0.1)
    
    consistency = consistent_periods / len(changes) if changes else 0
    
    # Determine strength
    abs_rate = abs(rate_of_change)
    if abs_rate > 1.0:
        strength = "stærk"
    elif abs_rate > 0.3:
        strength = "moderat"
    else:
        strength = "svag"
    
    # Check for acceleration (if we have 3+ periods)
    recent_acceleration = None
    if len(changes) >= 3:
        recent_changes = changes[-2:]
        earlier_changes = changes[-3:-1] if len(changes) >= 3 else []
        if earlier_changes:
            recent_avg = sum(recent_changes) / len(recent_changes)
            earlier_avg = sum(earlier_changes) / len(earlier_changes)
            if abs(recent_avg) > abs(earlier_avg) * 1.2:
                recent_acceleration = True
            elif abs(recent_avg) < abs(earlier_avg) * 0.8:
                recent_acceleration = False
    
    # Find inflection points (where trend changes direction)
    inflection_points = []
    for i in range(1, len(changes)):
        if (changes[i-1] > 0 and changes[i] < 0) or (changes[i-1] < 0 and changes[i] > 0):
            inflection_points.append(i)
    
    return TrendAnalysis(
        direction=direction,
        strength=strength,
        rate_of_change=rate_of_change,
        consistency=consistency,
        recent_acceleration=recent_acceleration,
        inflection_points=inflection_points
    )


def generate_trend_insight(entity: str, trend: TrendAnalysis, values: List[float]) -> str:
    """Generate human-readable insight from trend analysis."""
    if trend.direction == "stabil":
        return f"KEY INSIGHT: {entity} viser stabil udvikling ({values[-1]:.1f}%)"
    
    if trend.direction == "volatil":
        value_range = max(values) - min(values)
        return f"KEY INSIGHT: {entity} viser volatil udvikling (varierer mellem {min(values):.1f}% og {max(values):.1f}%, spredning: {value_range:.1f} procentpoint)"
    
    direction_text = trend.direction
    strength_text = trend.strength
    
    # Add acceleration info
    accel_text = ""
    if trend.recent_acceleration is True:
        accel_text = " med accelererende tendens"
    elif trend.recent_acceleration is False:
        accel_text = " med aftagende tendens"
    
    # Add consistency info
    consistency_text = ""
    if trend.consistency > 0.8:
        consistency_text = " - konsistent mønster"
    elif trend.consistency < 0.5:
        consistency_text = " - volatil udvikling"
    
    return (
        f"KEY INSIGHT: {entity}: {strength_text} {direction_text} trend "
        f"({values[0]:.1f}% til {values[-1]:.1f}%, "
        f"gennemsnitlig ændring: {trend.rate_of_change:+.2f} procentpoint per periode)"
        f"{accel_text}{consistency_text}"
    )


__all__ = [
    "StatisticalSummary",
    "TrendAnalysis",
    "calculate_statistical_summary",
    "calculate_percentile_rank",
    "compare_to_benchmark",
    "analyze_trend",
    "generate_trend_insight",
]
