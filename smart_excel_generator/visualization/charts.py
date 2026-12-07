"""Interactive Plotly charts for sensor time series, bounds, step changes, and correlations."""

from __future__ import annotations

from datetime import datetime
from typing import Dict, List, Optional, Sequence

import numpy as np
import plotly.graph_objects as go

from config.settings import SensorConfig


def build_sensor_timeseries_chart(
    config: SensorConfig,
    values: Sequence[float],
    timestamps: Optional[Sequence[Optional[datetime]]] = None,
    effective_targets: Optional[Sequence[float]] = None,
) -> go.Figure:
    """Plot a sensor's generated readings with strict min/max limits and target line."""
    x_axis = (
        [ts if ts is not None else i + 1 for i, ts in enumerate(timestamps)]
        if timestamps is not None and len(timestamps) == len(values)
        else list(range(1, len(values) + 1))
    )

    unit = "°C" if config.sensor_type == "temperature" else "%"
    line_color = "#E11D48" if config.sensor_type == "temperature" else "#0284C7"

    fig = go.Figure()

    # Strict upper and lower boundary lines
    fig.add_hline(
        y=config.upper_bound,
        line_dash="dash",
        line_color="#d9534f",
        annotation_text=f"Max {config.upper_bound}{unit}",
        annotation_position="top right",
    )
    fig.add_hline(
        y=config.lower_bound,
        line_dash="dash",
        line_color="#d9534f",
        annotation_text=f"Min {config.lower_bound}{unit}",
        annotation_position="bottom right",
    )
    fig.add_hline(
        y=config.target,
        line_dash="dot",
        line_color="#6c757d",
        annotation_text=f"Target {config.target}{unit}",
        annotation_position="top left",
    )

    if effective_targets is not None and len(effective_targets) == len(values):
        fig.add_trace(
            go.Scatter(
                x=x_axis,
                y=list(effective_targets),
                mode="lines",
                name="Effective Target",
                line=dict(color="#adb5bd", width=1.5, dash="dot"),
            )
        )

    fig.add_trace(
        go.Scatter(
            x=x_axis,
            y=list(values),
            mode="lines+markers",
            marker=dict(size=4),
            line=dict(color=line_color, width=2),
            name=f"{config.column_name} (Synthetic)",
        )
    )

    pad = config.variation * 0.15
    fig.update_layout(
        title=f"{config.column_name} ({config.sensor_type.title()}) — Strict Range [{config.lower_bound}, {config.upper_bound}]",
        xaxis_title="Timestamp" if timestamps is not None else "Row Index",
        yaxis_title=f"Reading ({unit})",
        yaxis=dict(range=[config.lower_bound - pad, config.upper_bound + pad], gridcolor="#E2E8F0"),
        xaxis=dict(gridcolor="#E2E8F0"),
        template="plotly_white",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#F8FAFC",
        font=dict(color="#0F172A"),
        height=360,
        margin=dict(l=40, r=20, t=50, b=40),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
    )
    return fig


def build_step_change_histogram(
    values: Sequence[float],
    column_name: str,
    max_change: Optional[float] = None,
) -> go.Figure:
    """Plot distribution of reading-to-reading changes to verify smooth transitions."""
    diffs = np.diff(np.asarray(values, dtype=float)) if len(values) > 1 else np.array([])
    fig = go.Figure()
    fig.add_trace(
        go.Histogram(
            x=diffs,
            nbinsx=30,
            marker_color="#4F46E5",
            name="Step Δ",
        )
    )
    if max_change is not None:
        fig.add_vline(x=max_change, line_dash="dash", line_color="#d9534f", annotation_text=f"+{max_change}")
        fig.add_vline(x=-max_change, line_dash="dash", line_color="#d9534f", annotation_text=f"-{max_change}")

    fig.update_layout(
        title=f"{column_name} — Step-to-Step Change Distribution",
        xaxis_title="Δ Between Consecutive Readings",
        yaxis_title="Frequency",
        xaxis=dict(gridcolor="#E2E8F0"),
        yaxis=dict(gridcolor="#E2E8F0"),
        template="plotly_white",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#F8FAFC",
        font=dict(color="#0F172A"),
        height=300,
        margin=dict(l=40, r=20, t=50, b=40),
    )
    return fig


def build_correlation_scatter(
    temp_name: str,
    temp_values: Sequence[float],
    hum_name: str,
    hum_values: Sequence[float],
) -> go.Figure:
    """Scatter plot illustrating temperature vs. humidity relationship."""
    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=list(temp_values),
            y=list(hum_values),
            mode="markers",
            marker=dict(size=6, opacity=0.65, color="#0284C7"),
            name="Readings",
        )
    )
    corr = float(np.corrcoef(temp_values, hum_values)[0, 1]) if len(temp_values) > 1 else 0.0
    fig.update_layout(
        title=f"{temp_name} vs. {hum_name} (Pearson r = {corr:.3f})",
        xaxis_title=f"{temp_name} (°C)",
        yaxis_title=f"{hum_name} (%)",
        xaxis=dict(gridcolor="#E2E8F0"),
        yaxis=dict(gridcolor="#E2E8F0"),
        template="plotly_white",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#F8FAFC",
        font=dict(color="#0F172A"),
        height=320,
        margin=dict(l=40, r=20, t=50, b=40),
    )
    return fig


def build_door_study_chart(
    timestamps: Sequence[datetime],
    series_dict: Dict[str, List[float]],
    title: str,
    y_title: str,
    set_value: float,
    room_value: Optional[float],
    events: Sequence[object],
    is_temperature: bool = True,
) -> go.Figure:
    """Plot Door Open/Close Study time series with shaded door-open intervals."""
    palette = (
        ["#E11D48", "#F97316", "#BE123C", "#EA580C"]
        if is_temperature
        else ["#0284C7", "#4F46E5", "#0EA5E9", "#6366F1"]
    )

    fig = go.Figure()
    for idx, (name, vals) in enumerate(series_dict.items()):
        fig.add_trace(
            go.Scatter(
                x=list(timestamps),
                y=vals,
                mode="lines+markers",
                marker=dict(size=4),
                line=dict(color=palette[idx % len(palette)], width=2.2),
                name=name,
            )
        )

    fig.add_hline(
        y=set_value,
        line_dash="dot",
        line_color="#0F766E",
        annotation_text=f"SV ({set_value})",
        annotation_position="top left",
    )
    if room_value is not None:
        fig.add_hline(
            y=room_value,
            line_dash="dash",
            line_color="#94A3B8",
            annotation_text=f"Room ({room_value})",
            annotation_position="bottom right",
        )

    for ev in events:
        fig.add_vrect(
            x0=ev.open_dt,
            x1=ev.close_dt,
            fillcolor="rgba(239, 68, 68, 0.14)",
            line_width=1,
            line_color="rgba(239, 68, 68, 0.45)",
            annotation_text="Door Open",
            annotation_position="top left",
        )

    fig.update_layout(
        title=title,
        xaxis_title="Time",
        yaxis_title=y_title,
        xaxis=dict(gridcolor="#E2E8F0"),
        yaxis=dict(gridcolor="#E2E8F0"),
        template="plotly_white",
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#F8FAFC",
        font=dict(color="#0F172A"),
        height=380,
        margin=dict(l=40, r=20, t=55, b=40),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
    )
    return fig
