"""Smart Excel Temperature & Humidity Data Generator (Strict Range Mode) — Streamlit UI."""

from __future__ import annotations

import io
import json
import sys
import zipfile
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

import pandas as pd
import streamlit as st

# Ensure project root is importable regardless of launch directory
APP_ROOT = Path(__file__).resolve().parent
if str(APP_ROOT) not in sys.path:
    sys.path.insert(0, str(APP_ROOT))

from config.settings import (
    DEFAULT_INTERVAL_UNITS,
    OPERATION_MODES,
    SEASON_OPTIONS,
    SMOOTHNESS_PRESETS,
    GenerationProfile,
    SensorConfig,
    default_sensor_config,
)
from config.sqlite_store import SQLiteSettingsStore
from engine.door_study_generator import (
    DoorEvent,
    DoorStudyConfig,
    DoorStudyResult,
    export_door_study_to_excel,
    generate_door_study,
)
from engine.pipeline import PipelineResult, run_workbook_generation
from engine.validation import summarize_validation_reports
from excel.column_mapper import auto_detect_mapping
from excel.excel_reader import (
    create_template_workbook_bytes,
    detect_header_row,
    inspect_worksheet,
    load_workbook_from_source,
    read_sheet_preview,
)
from visualization.charts import (
    build_correlation_scatter,
    build_door_study_chart,
    build_sensor_timeseries_chart,
    build_step_change_histogram,
)

DB_PATH = APP_ROOT / "data" / "generator_settings.db"


def _get_store() -> SQLiteSettingsStore:
    if "sqlite_store" not in st.session_state:
        st.session_state["sqlite_store"] = SQLiteSettingsStore(DB_PATH)
    return st.session_state["sqlite_store"]


def _ensure_widget_default(key: str, value: Any) -> None:
    if key not in st.session_state:
        st.session_state[key] = value


def _inject_light_mode_css() -> None:
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

        /* Ultra-Smooth AI Light Studio Canvas */
        html, body, .stApp,
        [data-testid="stAppViewContainer"],
        [data-testid="stMain"] {
            font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
            background:
                radial-gradient(circle at 12% 0%, rgba(79, 70, 229, 0.08) 0%, transparent 42%),
                radial-gradient(circle at 88% 4%, rgba(14, 165, 233, 0.09) 0%, transparent 40%),
                linear-gradient(180deg, #F8FAFF 0%, #F1F5F9 100%) !important;
            color: #0F172A !important;
        }
        [data-testid="stHeader"] {
            background: rgba(248, 250, 255, 0.85) !important;
            backdrop-filter: blur(10px) !important;
            border-bottom: 1px solid rgba(226, 232, 240, 0.7) !important;
        }
        [data-testid="stSidebar"],
        [data-testid="stSidebar"] > div:first-child {
            background-color: #FFFFFF !important;
            border-right: 1px solid #E2E8F0 !important;
            color: #0F172A !important;
        }

        /* Crisp Dark Text Across Every Element */
        .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6,
        .stApp p, .stApp label, .stApp span, .stApp li,
        [data-testid="stSidebar"] p,
        [data-testid="stSidebar"] label,
        [data-testid="stSidebar"] span,
        [data-testid="stSidebar"] h1,
        [data-testid="stSidebar"] h2,
        [data-testid="stSidebar"] h3 {
            color: #0F172A !important;
        }
        [data-testid="stCaptionContainer"] p,
        .stCaption {
            color: #475569 !important;
            font-size: 0.86rem !important;
        }

        /* AI Gradient Primary Buttons */
        .stButton > button[kind="primary"],
        .stDownloadButton > button[kind="primary"],
        button[data-testid="baseButton-primary"] {
            background: linear-gradient(135deg, #4F46E5 0%, #0EA5E9 100%) !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 10px !important;
            padding: 0.55rem 1.1rem !important;
            font-weight: 600 !important;
            box-shadow: 0 4px 14px rgba(79, 70, 229, 0.28) !important;
            transition: all 0.2s cubic-bezier(0.4, 0, 0.2, 1) !important;
        }
        .stButton > button[kind="primary"] *,
        .stDownloadButton > button[kind="primary"] *,
        button[data-testid="baseButton-primary"] * {
            color: #FFFFFF !important;
        }
        .stButton > button[kind="primary"]:hover,
        .stDownloadButton > button[kind="primary"]:hover,
        button[data-testid="baseButton-primary"]:hover {
            transform: translateY(-1px) !important;
            box-shadow: 0 6px 20px rgba(79, 70, 229, 0.38) !important;
            filter: brightness(1.04) !important;
        }

        /* Clean Secondary Buttons */
        .stButton > button[kind="secondary"],
        .stDownloadButton > button[kind="secondary"],
        button[data-testid="baseButton-secondary"] {
            background-color: #FFFFFF !important;
            color: #0F172A !important;
            border: 1px solid #CBD5E1 !important;
            border-radius: 10px !important;
            font-weight: 600 !important;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04) !important;
            transition: all 0.18s ease !important;
        }
        .stButton > button[kind="secondary"] *,
        .stDownloadButton > button[kind="secondary"] *,
        button[data-testid="baseButton-secondary"] * {
            color: #0F172A !important;
        }
        .stButton > button[kind="secondary"]:hover,
        .stDownloadButton > button[kind="secondary"]:hover,
        button[data-testid="baseButton-secondary"]:hover {
            background-color: #F8FAFF !important;
            border-color: #4F46E5 !important;
            color: #4F46E5 !important;
            transform: translateY(-1px) !important;
        }

        /* Inputs, Steppers, Selectboxes & Popover Menus */
        [data-baseweb="input"],
        [data-baseweb="base-input"],
        [data-baseweb="select"] > div {
            background-color: #FFFFFF !important;
            border-color: #CBD5E1 !important;
            border-radius: 9px !important;
        }
        [data-baseweb="input"] input,
        [data-baseweb="base-input"] input,
        [data-baseweb="select"] span,
        [data-baseweb="select"] input {
            color: #0F172A !important;
            background-color: transparent !important;
        }
        [data-testid="stNumberInput"] button {
            background-color: #F8FAFC !important;
            color: #0F172A !important;
            border-color: #E2E8F0 !important;
        }
        [data-baseweb="popover"],
        [data-baseweb="menu"],
        ul[role="listbox"] {
            background-color: #FFFFFF !important;
            color: #0F172A !important;
            border: 1px solid #E2E8F0 !important;
            box-shadow: 0 10px 25px rgba(15, 23, 42, 0.1) !important;
        }
        ul[role="listbox"] li,
        [data-baseweb="menu"] li {
            color: #0F172A !important;
            background-color: #FFFFFF !important;
        }
        ul[role="listbox"] li:hover,
        [data-baseweb="menu"] li:hover {
            background-color: #EEF2FF !important;
            color: #4338CA !important;
        }
        /* Multiselect Pill Tags */
        [data-baseweb="tag"] {
            background-color: #EEF2FF !important;
            color: #3730A3 !important;
            border: 1px solid #C7D2FE !important;
            border-radius: 6px !important;
        }
        [data-baseweb="tag"] span,
        [data-baseweb="tag"] svg {
            color: #3730A3 !important;
            fill: #3730A3 !important;
        }

        /* File Uploader & Upload Button */
        [data-testid="stFileUploaderDropzone"] {
            background: linear-gradient(180deg, #FFFFFF 0%, #F8FAFF 100%) !important;
            border: 1.5px dashed #A5B4FC !important;
            border-radius: 12px !important;
            color: #0F172A !important;
            transition: border-color 0.2s ease !important;
        }
        [data-testid="stFileUploaderDropzone"]:hover {
            border-color: #4F46E5 !important;
        }
        [data-testid="stFileUploaderDropzone"] * {
            color: #0F172A !important;
        }
        [data-testid="stFileUploaderDropzone"] button,
        [data-testid="stFileUploader"] button {
            background: #EEF2FF !important;
            color: #3730A3 !important;
            border: 1px solid #C7D2FE !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
            padding: 0.4rem 0.9rem !important;
        }
        [data-testid="stFileUploaderDropzone"] button *,
        [data-testid="stFileUploader"] button * {
            color: #3730A3 !important;
            fill: #3730A3 !important;
        }
        [data-testid="stFileUploaderDropzone"] button:hover,
        [data-testid="stFileUploader"] button:hover {
            background: #E0E7FF !important;
            border-color: #4F46E5 !important;
        }

        /* Alert Boxes (st.info, st.success, st.warning, st.error) */
        [data-testid="stAlert"],
        [data-testid="stNotification"],
        div[role="alert"] {
            background-color: #EFF6FF !important;
            border: 1px solid #BFDBFE !important;
            border-radius: 12px !important;
            color: #1E3A8A !important;
        }
        [data-testid="stAlert"] *,
        [data-testid="stNotification"] *,
        div[role="alert"] * {
            color: #1E3A8A !important;
        }
        [data-testid="stAlert"] svg,
        div[role="alert"] svg {
            fill: #2563EB !important;
            color: #2563EB !important;
        }

        /* Elevated White Cards, Borders & Expanders */
        [data-testid="stVerticalBlockBorderWrapper"] {
            background-color: #FFFFFF !important;
            border: 1px solid #E2E8F0 !important;
            border-radius: 16px !important;
            box-shadow: 0 4px 18px -4px rgba(15, 23, 42, 0.06) !important;
        }
        [data-testid="stExpander"] {
            background-color: #FFFFFF !important;
            border: 1px solid #E2E8F0 !important;
            border-radius: 12px !important;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03) !important;
        }
        [data-testid="stExpander"] summary,
        [data-testid="stExpander"] summary * {
            color: #0F172A !important;
            font-weight: 600 !important;
        }

        /* Segmented AI Pill Tabs (remove default red highlight bar) */
        [data-baseweb="tab-highlight"],
        [data-baseweb="tab-border"] {
            display: none !important;
        }
        [data-testid="stTabs"] [role="tablist"] {
            gap: 0.5rem !important;
            background-color: #E2E8F0 !important;
            padding: 0.3rem !important;
            border-radius: 12px !important;
            width: fit-content !important;
            border: none !important;
        }
        [data-testid="stTabs"] button[role="tab"] {
            color: #475569 !important;
            font-weight: 600 !important;
            border-radius: 9px !important;
            padding: 0.45rem 1rem !important;
            border: none !important;
            outline: none !important;
            box-shadow: none !important;
            transition: all 0.18s ease !important;
        }
        [data-testid="stTabs"] button[role="tab"][aria-selected="true"] {
            background-color: #FFFFFF !important;
            color: #4F46E5 !important;
            box-shadow: 0 1px 4px rgba(15, 23, 42, 0.08) !important;
        }

        /* Hero Banner & AI Step Bar */
        .hero-card {
            background: linear-gradient(135deg, #FFFFFF 0%, #EEF2FF 55%, #E0F2FE 100%);
            border: 1px solid #C7D2FE;
            border-radius: 18px;
            padding: 1.5rem 1.75rem;
            margin-bottom: 1.15rem;
            box-shadow: 0 10px 30px -10px rgba(79, 70, 229, 0.18);
        }
        .ai-eyebrow {
            display: inline-flex;
            align-items: center;
            gap: 0.4rem;
            background: linear-gradient(90deg, #4F46E5, #0EA5E9);
            color: #FFFFFF !important;
            font-size: 0.74rem;
            font-weight: 700;
            letter-spacing: 0.06em;
            text-transform: uppercase;
            padding: 0.25rem 0.75rem;
            border-radius: 999px;
            margin-bottom: 0.65rem;
        }
        .hero-title {
            font-size: 1.85rem;
            font-weight: 800;
            letter-spacing: -0.02em;
            color: #0F172A !important;
            margin: 0 0 0.35rem 0;
        }
        .hero-subtitle {
            color: #475569 !important;
            font-size: 0.96rem;
            margin: 0 0 0.9rem 0;
        }
        .badge-row {
            display: flex;
            flex-wrap: wrap;
            gap: 0.5rem;
        }
        .status-badge {
            display: inline-block;
            background-color: #FFFFFF;
            color: #4338CA !important;
            border: 1px solid #C7D2FE;
            font-size: 0.78rem;
            font-weight: 600;
            padding: 0.24rem 0.7rem;
            border-radius: 999px;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
        }
        .status-badge-blue {
            color: #0369A1 !important;
            border-color: #BAE6FD;
        }
        .status-badge-emerald {
            color: #047857 !important;
            border-color: #A7F3D0;
        }
        .stepper-bar {
            display: flex;
            flex-wrap: wrap;
            gap: 0.5rem;
            margin: 0.4rem 0 1.1rem 0;
        }
        .stepper-item {
            flex: 1;
            min-width: 130px;
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 10px;
            padding: 0.48rem 0.75rem;
            font-size: 0.82rem;
            font-weight: 600;
            color: #64748B !important;
            text-align: center;
        }
        .stepper-done {
            background: #EEF2FF;
            border-color: #C7D2FE;
            color: #4338CA !important;
        }
        .stepper-active {
            background: linear-gradient(135deg, #4F46E5 0%, #0EA5E9 100%);
            border-color: transparent;
            color: #FFFFFF !important;
            box-shadow: 0 4px 12px rgba(79, 70, 229, 0.22);
        }
        .step-header {
            display: flex;
            align-items: center;
            gap: 0.65rem;
            margin-top: 1.35rem;
            margin-bottom: 0.65rem;
        }
        .step-pill {
            background: linear-gradient(135deg, #4F46E5 0%, #0EA5E9 100%);
            color: #FFFFFF !important;
            font-size: 0.74rem;
            font-weight: 700;
            padding: 0.24rem 0.65rem;
            border-radius: 999px;
            letter-spacing: 0.04em;
        }
        .step-title {
            font-size: 1.2rem;
            font-weight: 700;
            color: #0F172A !important;
        }
        div[data-testid="stMetric"] {
            background-color: #FFFFFF !important;
            border: 1px solid #E2E8F0 !important;
            border-radius: 12px !important;
            padding: 0.8rem 1rem !important;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03) !important;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _render_step_header(step_label: str, title: str) -> None:
    st.markdown(
        f'<div class="step-header"><span class="step-pill">{step_label}</span>'
        f'<span class="step-title">{title}</span></div>',
        unsafe_allow_html=True,
    )


def _sync_sensor_to_widget_state(cfg: SensorConfig) -> None:
    """Push SensorConfig values into Streamlit widget keys so UI updates immediately."""
    col = cfg.column_name
    st.session_state[f"{col}_target"] = float(cfg.target)
    st.session_state[f"{col}_var"] = float(cfg.variation)
    st.session_state[f"{col}_dec"] = int(cfg.decimals)
    st.session_state[f"{col}_use_mc"] = cfg.max_change is not None
    if cfg.max_change is not None:
        st.session_state[f"{col}_mc"] = float(cfg.max_change)
    st.session_state[f"{col}_use_init"] = cfg.initial_value is not None
    if cfg.initial_value is not None:
        st.session_state[f"{col}_init"] = float(cfg.initial_value)
    st.session_state[f"{col}_smooth"] = cfg.smoothness
    preset = SMOOTHNESS_PRESETS[cfg.smoothness]
    st.session_state[f"{col}_{cfg.smoothness}_noise"] = round(
        float(cfg.noise_ratio if cfg.noise_ratio is not None else preset["noise_ratio"]) * 100.0,
        2,
    )
    st.session_state[f"{col}_{cfg.smoothness}_alpha"] = float(
        cfg.alpha if cfg.alpha is not None else preset["alpha"]
    )
    st.session_state[f"{col}_season"] = cfg.season
    st.session_state[f"{col}_daily"] = bool(cfg.use_daily_pattern)
    if cfg.sensor_type == "humidity":
        st.session_state[f"{col}_corr"] = cfg.correlation_mode
        if cfg.paired_temp_column:
            st.session_state[f"{col}_pair"] = cfg.paired_temp_column


def _sync_generation_to_widget_state(gen: Dict[str, Any]) -> None:
    """Push generation settings from SQLite/profile into Streamlit widget keys."""
    if "operation_mode" in gen and gen["operation_mode"] in OPERATION_MODES:
        st.session_state["gen_op_mode"] = gen["operation_mode"]
    if "row_count" in gen and gen["row_count"] is not None:
        st.session_state["gen_row_count"] = int(gen["row_count"])
    if "seed" in gen:
        st.session_state["gen_use_seed"] = gen["seed"] is not None
        if gen["seed"] is not None:
            st.session_state["gen_seed"] = int(gen["seed"])
    if "timestamp_mode" in gen and gen["timestamp_mode"] in ("existing", "fill_missing", "generate"):
        st.session_state["gen_ts_mode"] = gen["timestamp_mode"]
    if "interval_value" in gen and gen["interval_value"] is not None:
        st.session_state["gen_interval_val"] = int(gen["interval_value"])
    if "interval_unit" in gen and gen["interval_unit"] in DEFAULT_INTERVAL_UNITS:
        st.session_state["gen_interval_unit"] = gen["interval_unit"]
    if "start_timestamp" in gen and gen["start_timestamp"]:
        try:
            dt = datetime.strptime(gen["start_timestamp"], "%Y-%m-%d %H:%M:%S")
            st.session_state["gen_start_date"] = dt.date()
            st.session_state["gen_start_time"] = dt.time()
        except ValueError:
            pass
    if "ensure_distinct_column_stats" in gen:
        st.session_state["gen_distinct_stats"] = bool(gen["ensure_distinct_column_stats"])
    if "use_avg_diff" in gen:
        st.session_state["gen_use_avg_diff"] = bool(gen["use_avg_diff"])
    if "temp_avg_diff" in gen and gen["temp_avg_diff"] is not None:
        st.session_state["gen_temp_avg_diff"] = float(gen["temp_avg_diff"])
    if "hum_avg_diff" in gen and gen["hum_avg_diff"] is not None:
        st.session_state["gen_hum_avg_diff"] = float(gen["hum_avg_diff"])


def _init_session_state(store: SQLiteSettingsStore) -> None:
    if st.session_state.get("_sqlite_hydrated"):
        return

    base_defaults = {
        "workbook_bytes": None,
        "workbook_name": None,
        "is_xlsm": False,
        "sensor_configs": {},
        "pipeline_result": None,
        "loaded_profile": None,
        "default_temp_preset": store.load_default_preset("temperature"),
        "default_hum_preset": store.load_default_preset("humidity"),
        "_last_persisted_snapshot": None,
    }
    for key, val in base_defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val

    saved_state = store.load_session_state()
    if saved_state:
        saved_sensors = saved_state.get("sensor_configs", {})
        restored_configs: Dict[str, SensorConfig] = {}
        for col_name, cfg_dict in saved_sensors.items():
            cfg = SensorConfig.from_dict(cfg_dict)
            restored_configs[col_name] = cfg
            _sync_sensor_to_widget_state(cfg)
        st.session_state["sensor_configs"] = restored_configs

        gen_settings = saved_state.get("generation_settings", {})
        if gen_settings:
            _sync_generation_to_widget_state(gen_settings)
        st.session_state["_last_persisted_snapshot"] = json.dumps(saved_state, sort_keys=True)

    st.session_state["_sqlite_hydrated"] = True


def _persist_session_settings(
    store: SQLiteSettingsStore,
    sensor_configs: Dict[str, SensorConfig],
    generation_settings: Dict[str, Any],
) -> None:
    payload = {
        "sensor_configs": {name: cfg.to_dict() for name, cfg in sensor_configs.items()},
        "generation_settings": generation_settings,
    }
    serialized = json.dumps(payload, sort_keys=True)
    if serialized != st.session_state.get("_last_persisted_snapshot"):
        store.save_session_state(payload)
        st.session_state["_last_persisted_snapshot"] = serialized


def _format_preview_dataframe(
    df: pd.DataFrame,
    date_column: Optional[str] = None,
    time_column: Optional[str] = None,
    timestamp_column: Optional[str] = None,
    sensor_configs: Optional[Sequence[SensorConfig]] = None,
) -> pd.DataFrame:
    """Format Date (dd/mm/yyyy), Time (hh:mm), and sensor (vv.v) columns for UI display."""
    out = df.copy()
    if date_column and date_column in out.columns:
        out[date_column] = out[date_column].map(
            lambda v: v.strftime("%d/%m/%Y") if isinstance(v, (date, datetime)) else v
        )
    if time_column and time_column in out.columns:
        out[time_column] = out[time_column].map(
            lambda v: v.strftime("%H:%M") if isinstance(v, (time, datetime)) else v
        )
    if timestamp_column and timestamp_column in out.columns:
        out[timestamp_column] = out[timestamp_column].map(
            lambda v: v.strftime("%d/%m/%Y %H:%M") if isinstance(v, datetime) else v
        )
    if sensor_configs:
        for cfg in sensor_configs:
            if cfg.column_name in out.columns:
                dec = cfg.decimals
                out[cfg.column_name] = out[cfg.column_name].map(
                    lambda v, d=dec: f"{float(v):.{d}f}"
                    if isinstance(v, (int, float)) and not isinstance(v, bool)
                    else v
                )
    return out


def _render_sidebar_profiles(store: SQLiteSettingsStore) -> None:
    st.sidebar.markdown("### Saved Profiles (SQLite)")
    profile_names = store.list_profiles()
    if profile_names:
        selected = st.sidebar.selectbox(
            "Select saved profile",
            options=profile_names,
            index=0,
        )
        sb_c1, sb_c2 = st.sidebar.columns(2)
        with sb_c1:
            if st.button("Apply", use_container_width=True, key="sb_apply_profile"):
                profile = store.load_profile(selected)
                if profile is not None:
                    st.session_state["loaded_profile"] = profile
                    new_configs = {s.column_name: s for s in profile.sensors}
                    st.session_state["sensor_configs"] = new_configs
                    for cfg in new_configs.values():
                        _sync_sensor_to_widget_state(cfg)
                    _sync_generation_to_widget_state(
                        {
                            "operation_mode": profile.operation_mode,
                            "row_count": profile.row_count,
                            "seed": profile.seed,
                            "timestamp_mode": profile.timestamp_mode,
                            "interval_value": profile.interval_value,
                            "interval_unit": profile.interval_unit,
                            "start_timestamp": profile.start_timestamp,
                            "ensure_distinct_column_stats": profile.ensure_distinct_column_stats,
                        }
                    )
                    _persist_session_settings(
                        store,
                        new_configs,
                        {
                            "operation_mode": profile.operation_mode,
                            "row_count": profile.row_count,
                            "seed": profile.seed,
                            "timestamp_mode": profile.timestamp_mode,
                            "interval_value": profile.interval_value,
                            "interval_unit": profile.interval_unit,
                            "start_timestamp": profile.start_timestamp,
                            "ensure_distinct_column_stats": profile.ensure_distinct_column_stats,
                        },
                    )
                    st.sidebar.success(f"Applied '{profile.name}'.")
                    st.rerun()
        with sb_c2:
            if st.button("Delete", use_container_width=True, key="sb_delete_profile"):
                store.delete_profile(selected)
                st.sidebar.info(f"Deleted '{selected}'.")
                st.rerun()
    else:
        st.sidebar.caption("No saved SQLite profiles yet. Save one in Step 4.")

    uploaded_profile = st.sidebar.file_uploader("Import profile (.json)", type=["json"], key="import_profile")
    if uploaded_profile is not None:
        try:
            profile = GenerationProfile.from_json(uploaded_profile.getvalue().decode("utf-8"))
            store.save_profile(profile)
            st.session_state["loaded_profile"] = profile
            new_configs = {s.column_name: s for s in profile.sensors}
            st.session_state["sensor_configs"] = new_configs
            for cfg in new_configs.values():
                _sync_sensor_to_widget_state(cfg)
            st.sidebar.success(f"Imported & saved '{profile.name}' to SQLite.")
        except Exception as exc:
            st.sidebar.error(f"Invalid profile JSON: {exc}")

    st.sidebar.divider()
    st.sidebar.markdown("### Session Persistence")
    st.sidebar.caption(
        "All sensor defaults, updates, and generation settings are auto-saved in SQLite across sessions."
    )
    if st.sidebar.button("Reset Saved Session Defaults", use_container_width=True):
        store.clear_session_state()
        st.session_state["sensor_configs"] = {}
        st.session_state["_last_persisted_snapshot"] = None
        st.sidebar.warning("Cleared saved session state.")
        st.rerun()

    st.sidebar.divider()
    st.sidebar.info(
        "**Synthetic Data Notice**\n\n"
        "Generated values are synthetic readings bounded to your configured limits "
        "for simulation, testing, or analysis — not verified physical measurements."
    )


def _render_default_presets_panel(
    store: SQLiteSettingsStore,
    selected_temp_cols: List[str],
    selected_hum_cols: List[str],
    existing_configs: Dict[str, SensorConfig],
    suggested_pairs: Dict[str, Optional[str]],
) -> None:
    """Separate Default Temperature & Default Humidity panels with Apply-to-All buttons."""
    temp_preset: SensorConfig = st.session_state["default_temp_preset"]
    hum_preset: SensorConfig = st.session_state["default_hum_preset"]

    st.markdown("#### Default Sensor Presets (Saved in SQLite & Apply to All)")
    col_t_card, col_h_card = st.columns(2)

    with col_t_card:
        with st.container(border=True):
            st.markdown("##### 🌡️ Default Temperature Settings")
            _ensure_widget_default("def_temp_target", float(temp_preset.target))
            _ensure_widget_default("def_temp_var", float(temp_preset.variation))
            _ensure_widget_default("def_temp_dec", int(temp_preset.decimals))
            _ensure_widget_default("def_temp_smooth", temp_preset.smoothness)
            _ensure_widget_default("def_temp_use_mc", temp_preset.max_change is not None)
            _ensure_widget_default("def_temp_mc", float(temp_preset.max_change or 0.4))
            _ensure_widget_default("def_temp_season", temp_preset.season)
            _ensure_widget_default("def_temp_daily", bool(temp_preset.use_daily_pattern))

            dt1, dt2, dt3 = st.columns(3)
            with dt1:
                dt_target = float(st.number_input("Default Target (°C)", step=0.5, key="def_temp_target"))
            with dt2:
                dt_var = float(st.number_input("Variation (± °C)", min_value=0.01, step=0.5, key="def_temp_var"))
            with dt3:
                dt_dec = int(st.number_input("Decimals", min_value=0, max_value=6, step=1, key="def_temp_dec"))

            dt4, dt5, dt6 = st.columns(3)
            with dt4:
                dt_smooth = st.selectbox("Smoothness", options=["smooth", "natural", "dynamic"], key="def_temp_smooth")
            with dt5:
                dt_use_mc = st.checkbox("Limit step Δ", key="def_temp_use_mc")
                dt_mc = (
                    float(st.number_input("Max step (°C)", min_value=0.01, step=0.1, key="def_temp_mc"))
                    if dt_use_mc
                    else None
                )
            with dt6:
                dt_season = st.selectbox("Season", options=SEASON_OPTIONS, key="def_temp_season")
                dt_daily = st.checkbox("Daily cycle", key="def_temp_daily")

            if st.button(
                f"Save & Apply to All Temperature Sensors ({len(selected_temp_cols)})",
                type="primary",
                use_container_width=True,
                key="apply_all_temp_btn",
            ):
                new_t_preset = SensorConfig(
                    column_name="__default_temperature__",
                    sensor_type="temperature",
                    target=dt_target,
                    variation=dt_var,
                    decimals=dt_dec,
                    smoothness=dt_smooth,
                    max_change=dt_mc,
                    season=dt_season,
                    use_daily_pattern=dt_daily,
                )
                store.save_default_preset(new_t_preset)
                st.session_state["default_temp_preset"] = new_t_preset

                for col_name in selected_temp_cols:
                    updated = SensorConfig(
                        column_name=col_name,
                        sensor_type="temperature",
                        target=dt_target,
                        variation=dt_var,
                        decimals=dt_dec,
                        smoothness=dt_smooth,
                        max_change=dt_mc,
                        season=dt_season,
                        use_daily_pattern=dt_daily,
                    )
                    existing_configs[col_name] = updated
                    _sync_sensor_to_widget_state(updated)

                st.session_state["sensor_configs"] = existing_configs
                _persist_session_settings(store, existing_configs, _current_generation_dict())
                st.success(f"Saved Default Temperature & applied to {len(selected_temp_cols)} sensor(s).")
                st.rerun()

    with col_h_card:
        with st.container(border=True):
            st.markdown("##### 💧 Default Humidity Settings")
            _ensure_widget_default("def_hum_target", float(hum_preset.target))
            _ensure_widget_default("def_hum_var", float(hum_preset.variation))
            _ensure_widget_default("def_hum_dec", int(hum_preset.decimals))
            _ensure_widget_default("def_hum_smooth", hum_preset.smoothness)
            _ensure_widget_default("def_hum_use_mc", hum_preset.max_change is not None)
            _ensure_widget_default("def_hum_mc", float(hum_preset.max_change or 1.2))
            _ensure_widget_default("def_hum_corr", hum_preset.correlation_mode)
            _ensure_widget_default("def_hum_season", hum_preset.season)
            _ensure_widget_default("def_hum_daily", bool(hum_preset.use_daily_pattern))

            dh1, dh2, dh3 = st.columns(3)
            with dh1:
                dh_target = float(st.number_input("Default Target (%)", step=0.5, key="def_hum_target"))
            with dh2:
                dh_var = float(st.number_input("Variation (± %)", min_value=0.01, step=0.5, key="def_hum_var"))
            with dh3:
                dh_dec = int(st.number_input("Decimals", min_value=0, max_value=6, step=1, key="def_hum_dec"))

            dh4, dh5, dh6 = st.columns(3)
            with dh4:
                dh_smooth = st.selectbox("Smoothness", options=["smooth", "natural", "dynamic"], key="def_hum_smooth")
                dh_corr = st.selectbox("Correlation", options=["independent", "mild", "strong"], key="def_hum_corr")
            with dh5:
                dh_use_mc = st.checkbox("Limit step Δ", key="def_hum_use_mc")
                dh_mc = (
                    float(st.number_input("Max step (%)", min_value=0.01, step=0.1, key="def_hum_mc"))
                    if dh_use_mc
                    else None
                )
            with dh6:
                dh_season = st.selectbox("Season", options=SEASON_OPTIONS, key="def_hum_season")
                dh_daily = st.checkbox("Daily cycle", key="def_hum_daily")

            if st.button(
                f"Save & Apply to All Humidity Sensors ({len(selected_hum_cols)})",
                type="primary",
                use_container_width=True,
                key="apply_all_hum_btn",
            ):
                new_h_preset = SensorConfig(
                    column_name="__default_humidity__",
                    sensor_type="humidity",
                    target=dh_target,
                    variation=dh_var,
                    decimals=dh_dec,
                    smoothness=dh_smooth,
                    max_change=dh_mc,
                    correlation_mode=dh_corr,
                    season=dh_season,
                    use_daily_pattern=dh_daily,
                )
                store.save_default_preset(new_h_preset)
                st.session_state["default_hum_preset"] = new_h_preset

                for col_name in selected_hum_cols:
                    prev_pair = (
                        existing_configs[col_name].paired_temp_column
                        if col_name in existing_configs
                        else suggested_pairs.get(col_name)
                    )
                    if not prev_pair and selected_temp_cols:
                        prev_pair = selected_temp_cols[0]
                    updated = SensorConfig(
                        column_name=col_name,
                        sensor_type="humidity",
                        target=dh_target,
                        variation=dh_var,
                        decimals=dh_dec,
                        smoothness=dh_smooth,
                        max_change=dh_mc,
                        paired_temp_column=prev_pair if dh_corr != "independent" else None,
                        correlation_mode=dh_corr,
                        season=dh_season,
                        use_daily_pattern=dh_daily,
                    )
                    existing_configs[col_name] = updated
                    _sync_sensor_to_widget_state(updated)

                st.session_state["sensor_configs"] = existing_configs
                _persist_session_settings(store, existing_configs, _current_generation_dict())
                st.success(f"Saved Default Humidity & applied to {len(selected_hum_cols)} sensor(s).")
                st.rerun()


def _current_generation_dict() -> Dict[str, Any]:
    s_date = st.session_state.get("gen_start_date", datetime(2026, 1, 1).date())
    s_time = st.session_state.get("gen_start_time", datetime(2026, 1, 1, 9, 0, 0).time())
    start_dt = datetime.combine(s_date, s_time)
    use_seed = st.session_state.get("gen_use_seed", True)
    return {
        "operation_mode": st.session_state.get("gen_op_mode", "fill_empty"),
        "row_count": int(st.session_state.get("gen_row_count", 1000)),
        "seed": int(st.session_state.get("gen_seed", 42)) if use_seed else None,
        "timestamp_mode": st.session_state.get("gen_ts_mode", "existing"),
        "interval_value": int(st.session_state.get("gen_interval_val", 5)),
        "interval_unit": st.session_state.get("gen_interval_unit", "minutes"),
        "start_timestamp": start_dt.strftime("%Y-%m-%d %H:%M:%S"),
        "ensure_distinct_column_stats": bool(st.session_state.get("gen_distinct_stats", True)),
        "use_avg_diff": bool(st.session_state.get("gen_use_avg_diff", True)),
        "temp_avg_diff": float(st.session_state.get("gen_temp_avg_diff", 1.0)),
        "hum_avg_diff": float(st.session_state.get("gen_hum_avg_diff", 3.0)),
    }


def main() -> None:
    st.set_page_config(
        page_title="Smart Excel Temp & Humidity Generator",
        page_icon="🌡️",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    _inject_light_mode_css()
    store = _get_store()
    _init_session_state(store)
    _render_sidebar_profiles(store)

    st.markdown(
        """
        <div class="hero-card">
            <div class="ai-eyebrow">✦ AI Environmental Stochastic Studio</div>
            <div class="hero-title">Smart Excel Temperature &amp; Humidity Generator</div>
            <div class="hero-subtitle">
                Strict Range Mode — Bounded mean-reverting generation with multi-sensor diversity,
                SQLite persistence, and structure-preserving Excel export.
            </div>
            <div class="badge-row">
                <span class="status-badge">✓ Strict Range Guard</span>
                <span class="status-badge status-badge-emerald">● SQLite Auto-Save Active</span>
                <span class="status-badge status-badge-blue">dd/mm/yyyy · hh:mm · vv.v</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    has_wb = st.session_state.get("workbook_bytes") is not None
    has_res = st.session_state.get("pipeline_result") is not None
    step_states = [
        ("1. Workbook", "stepper-done" if has_wb else "stepper-active"),
        ("2. Column Mapping", "stepper-done" if has_wb else ""),
        ("3. Sensor Presets", "stepper-done" if has_res else ("stepper-active" if has_wb else "")),
        ("4. Engine & Seed", "stepper-done" if has_res else ("stepper-active" if has_wb else "")),
        ("5. Validate & Export", "stepper-active" if has_res else ""),
    ]
    stepper_html = "".join(
        f'<div class="stepper-item {cls}">{label}</div>' for label, cls in step_states
    )
    st.markdown(f'<div class="stepper-bar">{stepper_html}</div>', unsafe_allow_html=True)

    tab_single, tab_door, tab_batch = st.tabs(
        ["✨ Single Workbook Studio", "🚪 Door Open/Close Study", "🗂️ Batch Processor"]
    )

    with tab_single:
        _render_single_workbook_workflow(store)

    with tab_door:
        _render_door_study_workflow(store)

    with tab_batch:
        _render_batch_workflow(store)


def _render_single_workbook_workflow(store: SQLiteSettingsStore) -> None:
    # ------------------------------------------------------------------
    # Step 1 — Workbook
    # ------------------------------------------------------------------
    _render_step_header("STEP 1", "Workbook Upload & Inspection")
    with st.container(border=True):
        col_up, col_tpl = st.columns([3, 1])

        with col_up:
            uploaded = st.file_uploader(
                "Upload your Excel workbook (.xlsx or .xlsm)",
                type=["xlsx", "xlsm"],
                key="single_workbook_uploader",
            )
        with col_tpl:
            st.write("")
            st.write("")
            if st.button("Load Sample Workbook", use_container_width=True):
                st.session_state["workbook_bytes"] = create_template_workbook_bytes()
                st.session_state["workbook_name"] = "sample_multi_sensor.xlsx"
                st.session_state["is_xlsm"] = False
                st.session_state["pipeline_result"] = None

        if uploaded is not None:
            raw_bytes = uploaded.getvalue()
            if raw_bytes != st.session_state.get("workbook_bytes"):
                st.session_state["workbook_bytes"] = raw_bytes
                st.session_state["workbook_name"] = uploaded.name
                st.session_state["is_xlsm"] = uploaded.name.lower().endswith(".xlsm")
                st.session_state["pipeline_result"] = None

        wb_bytes = st.session_state.get("workbook_bytes")
        if not wb_bytes:
            st.info("Upload an Excel workbook or click **Load Sample Workbook** to begin.")
            return

        is_xlsm = bool(st.session_state.get("is_xlsm", False))
        wb = load_workbook_from_source(wb_bytes, keep_vba=is_xlsm, data_only=False)

        col_sheet, col_hdr = st.columns([2, 1])
        with col_sheet:
            sheet_name = st.selectbox("Target worksheet", options=wb.sheetnames, index=0)
        ws = wb[sheet_name]
        detected_hdr = detect_header_row(ws)
        with col_hdr:
            header_row = int(
                st.number_input(
                    "Header row (1-based)",
                    min_value=1,
                    max_value=max(1, ws.max_row or 1),
                    value=detected_hdr,
                    step=1,
                )
            )

        inspection = inspect_worksheet(wb, sheet_name=sheet_name, header_row=header_row)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Workbook", st.session_state["workbook_name"])
        m2.metric("Detected Columns", len(inspection.columns))
        m3.metric("Existing Data Rows", inspection.data_row_count)
        m4.metric("Sheets in Workbook", len(wb.sheetnames))

        with st.expander("Preview Original Worksheet Data", expanded=False):
            preview_df = read_sheet_preview(wb, sheet_name, inspection, max_rows=50)
            detected_preview = auto_detect_mapping(inspection)
            st.dataframe(
                _format_preview_dataframe(
                    preview_df,
                    date_column=detected_preview.date_column,
                    time_column=detected_preview.time_column,
                    timestamp_column=detected_preview.timestamp_column,
                ),
                use_container_width=True,
            )

    if not inspection.columns:
        st.warning("No columns detected on this worksheet at the selected header row.")
        return

    # ------------------------------------------------------------------
    # Step 2 — Column Mapping
    # ------------------------------------------------------------------
    _render_step_header("STEP 2", "Column Mapping")
    with st.container(border=True):
        detected = auto_detect_mapping(inspection)
        all_col_names = [c.name for c in inspection.columns]

        default_layout = (
            "Separate Date & Time columns"
            if (detected.date_column or detected.time_column or not detected.timestamp_column)
            else "Single Timestamp column"
        )
        temporal_layout = st.radio(
            "Date & Time column layout",
            options=["Separate Date & Time columns", "Single Timestamp column"],
            index=0 if default_layout == "Separate Date & Time columns" else 1,
            horizontal=True,
        )

        date_column: Optional[str] = None
        time_column: Optional[str] = None
        timestamp_column: Optional[str] = None

        if temporal_layout == "Separate Date & Time columns":
            c_date, c_time, c_temp, c_hum = st.columns(4)
            date_options = ["<None>"] + all_col_names
            default_date_idx = date_options.index(detected.date_column) if detected.date_column in date_options else 0
            with c_date:
                sel_date = st.selectbox("Date column (dd/mm/yyyy)", options=date_options, index=default_date_idx)
                date_column = None if sel_date == "<None>" else sel_date

            time_options = ["<None>"] + [c for c in all_col_names if c != date_column]
            default_time_idx = time_options.index(detected.time_column) if detected.time_column in time_options else 0
            with c_time:
                sel_time = st.selectbox("Time column (hh:mm)", options=time_options, index=default_time_idx)
                time_column = None if sel_time == "<None>" else sel_time
        else:
            c_ts, c_temp, c_hum = st.columns(3)
            ts_options = ["<None / Auto-Generate>"] + all_col_names
            default_ts_idx = (
                ts_options.index(detected.timestamp_column)
                if detected.timestamp_column in ts_options
                else 0
            )
            with c_ts:
                selected_ts = st.selectbox("Timestamp column", options=ts_options, index=default_ts_idx)
                timestamp_column = None if selected_ts == "<None / Auto-Generate>" else selected_ts

        excluded_temporal = {c for c in (date_column, time_column, timestamp_column) if c is not None}

        with c_temp:
            selected_temp_cols = st.multiselect(
                "Temperature columns",
                options=[c for c in all_col_names if c not in excluded_temporal],
                default=[c for c in detected.temperature_columns if c not in excluded_temporal],
            )
        with c_hum:
            selected_hum_cols = st.multiselect(
                "Humidity columns",
                options=[c for c in all_col_names if c not in excluded_temporal and c not in selected_temp_cols],
                default=[
                    c
                    for c in detected.humidity_columns
                    if c not in excluded_temporal and c not in selected_temp_cols
                ],
            )

    selected_sensors = [(col, "temperature") for col in selected_temp_cols] + [
        (col, "humidity") for col in selected_hum_cols
    ]

    if not selected_sensors:
        st.warning("Select at least one Temperature or Humidity column to configure generation.")
        return

    # ------------------------------------------------------------------
    # Step 3 — Sensor Configuration
    # ------------------------------------------------------------------
    _render_step_header("STEP 3", "Sensor Configuration (Strict Range Mode)")
    existing_configs: Dict[str, SensorConfig] = st.session_state.get("sensor_configs", {})

    _render_default_presets_panel(
        store=store,
        selected_temp_cols=selected_temp_cols,
        selected_hum_cols=selected_hum_cols,
        existing_configs=existing_configs,
        suggested_pairs=detected.suggested_pairs,
    )

    active_configs: List[SensorConfig] = []

    for col_name, sensor_type in selected_sensors:
        cfg = existing_configs.get(col_name)
        if cfg is None or cfg.sensor_type != sensor_type:
            preset_base: SensorConfig = (
                st.session_state["default_temp_preset"]
                if sensor_type == "temperature"
                else st.session_state["default_hum_preset"]
            )
            cfg = SensorConfig.from_dict(preset_base.to_dict())
            cfg.column_name = col_name
            if sensor_type == "humidity":
                cfg.paired_temp_column = detected.suggested_pairs.get(col_name)
            _sync_sensor_to_widget_state(cfg)

        _ensure_widget_default(f"{col_name}_target", float(cfg.target))
        _ensure_widget_default(f"{col_name}_var", float(cfg.variation))
        _ensure_widget_default(f"{col_name}_dec", int(cfg.decimals))
        _ensure_widget_default(f"{col_name}_use_mc", cfg.max_change is not None)
        _ensure_widget_default(
            f"{col_name}_mc",
            float(cfg.max_change or (0.4 if sensor_type == "temperature" else 1.2)),
        )
        _ensure_widget_default(f"{col_name}_use_init", cfg.initial_value is not None)
        _ensure_widget_default(f"{col_name}_smooth", cfg.smoothness)
        _ensure_widget_default(f"{col_name}_season", cfg.season)
        _ensure_widget_default(f"{col_name}_daily", bool(cfg.use_daily_pattern))

        unit = "°C" if sensor_type == "temperature" else "%"
        with st.expander(
            f"{col_name} ({sensor_type.title()}) — Range [{cfg.lower_bound:.{cfg.decimals}f}, {cfg.upper_bound:.{cfg.decimals}f}] {unit}",
            expanded=True,
        ):
            r1, r2, r3, r4, r5 = st.columns(5)
            with r1:
                target = float(
                    st.number_input(
                        f"Target ({unit})",
                        step=0.5,
                        key=f"{col_name}_target",
                    )
                )
            with r2:
                variation = float(
                    st.number_input(
                        f"Variation (± {unit})",
                        min_value=0.01,
                        step=0.5,
                        key=f"{col_name}_var",
                    )
                )
            with r3:
                decimals = int(
                    st.number_input(
                        "Decimal places",
                        min_value=0,
                        max_value=6,
                        step=1,
                        key=f"{col_name}_dec",
                    )
                )
            with r4:
                use_max_change = st.checkbox(
                    "Limit max step Δ",
                    key=f"{col_name}_use_mc",
                )
                max_change = (
                    float(
                        st.number_input(
                            f"Max change / reading ({unit})",
                            min_value=0.01,
                            step=0.1,
                            key=f"{col_name}_mc",
                        )
                    )
                    if use_max_change
                    else None
                )
            with r5:
                use_init = st.checkbox(
                    "Custom initial value",
                    key=f"{col_name}_use_init",
                )
                init_key = f"{col_name}_init"
                lower_b = target - variation
                upper_b = target + variation
                _ensure_widget_default(
                    init_key,
                    float(min(max(cfg.initial_value if cfg.initial_value is not None else target, lower_b), upper_b)),
                )
                st.session_state[init_key] = float(
                    min(max(st.session_state[init_key], lower_b), upper_b)
                )
                initial_value = (
                    float(
                        st.number_input(
                            f"Initial reading ({unit})",
                            min_value=lower_b,
                            max_value=upper_b,
                            step=0.1,
                            key=init_key,
                        )
                    )
                    if use_init
                    else None
                )

            st.caption(
                f"Strict Permitted Range: **{target - variation:.{decimals}f}{unit} ≤ Xₜ ≤ {target + variation:.{decimals}f}{unit}**"
            )

            s1, s2, s3, s4 = st.columns(4)
            with s1:
                smoothness = st.selectbox(
                    "Fluctuation mode",
                    options=["smooth", "natural", "dynamic"],
                    key=f"{col_name}_smooth",
                )
            preset = SMOOTHNESS_PRESETS[smoothness]
            default_noise_ratio = (
                cfg.noise_ratio
                if cfg.noise_ratio is not None and cfg.smoothness == smoothness
                else preset["noise_ratio"]
            )
            default_alpha = (
                cfg.alpha
                if cfg.alpha is not None and cfg.smoothness == smoothness
                else preset["alpha"]
            )
            noise_key = f"{col_name}_{smoothness}_noise"
            alpha_key = f"{col_name}_{smoothness}_alpha"
            _ensure_widget_default(noise_key, round(default_noise_ratio * 100.0, 2))
            _ensure_widget_default(alpha_key, float(default_alpha))

            with s2:
                noise_pct = float(
                    st.slider(
                        "Noise (% of range width)",
                        min_value=0.5,
                        max_value=20.0,
                        step=0.25,
                        key=noise_key,
                    )
                )
            with s3:
                alpha = float(
                    st.slider(
                        "Mean reversion (α)",
                        min_value=0.01,
                        max_value=0.60,
                        step=0.01,
                        key=alpha_key,
                    )
                )
            with s4:
                season = st.selectbox(
                    "Season profile",
                    options=SEASON_OPTIONS,
                    key=f"{col_name}_season",
                )

            adv1, adv2, adv3 = st.columns(3)
            with adv1:
                use_daily = st.checkbox(
                    "Apply daily diurnal cycle",
                    key=f"{col_name}_daily",
                )
            paired_temp: Optional[str] = None
            corr_mode = "independent"
            if sensor_type == "humidity" and selected_temp_cols:
                _ensure_widget_default(f"{col_name}_corr", cfg.correlation_mode)
                with adv2:
                    corr_mode = st.selectbox(
                        "Sensor relationship",
                        options=["independent", "mild", "strong"],
                        format_func=lambda x: {
                            "independent": "Independent generation (Default)",
                            "mild": "Mild environmental correlation",
                            "strong": "Strong environmental correlation",
                        }[x],
                        key=f"{col_name}_corr",
                    )
                with adv3:
                    if corr_mode != "independent":
                        pair_key = f"{col_name}_pair"
                        default_pair = (
                            cfg.paired_temp_column
                            if cfg.paired_temp_column in selected_temp_cols
                            else selected_temp_cols[0]
                        )
                        _ensure_widget_default(pair_key, default_pair)
                        if st.session_state[pair_key] not in selected_temp_cols:
                            st.session_state[pair_key] = selected_temp_cols[0]
                        paired_temp = st.selectbox(
                            "Correlated temperature sensor",
                            options=selected_temp_cols,
                            key=pair_key,
                        )

            updated_cfg = SensorConfig(
                column_name=col_name,
                sensor_type=sensor_type,
                target=target,
                variation=variation,
                decimals=decimals,
                smoothness=smoothness,
                alpha=alpha,
                noise_ratio=noise_pct / 100.0,
                max_change=max_change,
                initial_value=initial_value,
                paired_temp_column=paired_temp,
                correlation_mode=corr_mode,
                season=season,
                use_daily_pattern=use_daily,
            )
            existing_configs[col_name] = updated_cfg
            active_configs.append(updated_cfg)

    st.session_state["sensor_configs"] = existing_configs

    # ------------------------------------------------------------------
    # Step 4 — Generation Settings
    # ------------------------------------------------------------------
    _render_step_header("STEP 4", "Generation & Auto-Save")
    with st.container(border=True):
        _ensure_widget_default("gen_op_mode", "fill_empty")
        _ensure_widget_default(
            "gen_row_count",
            inspection.data_row_count if inspection.data_row_count > 0 else 1000,
        )
        _ensure_widget_default("gen_use_seed", True)
        _ensure_widget_default("gen_seed", 42)
        _ensure_widget_default("gen_ts_mode", "existing")
        _ensure_widget_default("gen_start_date", datetime(2026, 1, 1).date())
        _ensure_widget_default("gen_start_time", datetime(2026, 1, 1, 9, 0, 0).time())
        _ensure_widget_default("gen_interval_val", 5)
        _ensure_widget_default("gen_interval_unit", "minutes")
        _ensure_widget_default("gen_distinct_stats", True)
        _ensure_widget_default("gen_use_avg_diff", True)
        _ensure_widget_default("gen_temp_avg_diff", 1.0)
        _ensure_widget_default("gen_hum_avg_diff", 3.0)

        g1, g2, g3, g4 = st.columns(4)
        with g1:
            operation_mode = st.selectbox(
                "Excel operation",
                options=OPERATION_MODES,
                format_func=lambda m: {
                    "fill_empty": "Fill empty cells",
                    "replace": "Replace existing values",
                    "append": "Append new records",
                }[m],
                key="gen_op_mode",
            )
        with g2:
            min_rows = (
                inspection.data_row_count
                if (operation_mode == "fill_empty" and inspection.data_row_count > 0)
                else 1
            )
            st.session_state["gen_row_count"] = max(
                min_rows,
                min(100000, int(st.session_state["gen_row_count"])),
            )
            row_count = int(
                st.number_input(
                    "Number of rows",
                    min_value=min_rows,
                    max_value=100000,
                    step=50,
                    key="gen_row_count",
                    help=(
                        f"Worksheet currently has {inspection.data_row_count} data row(s). "
                        "In 'Fill empty cells' mode, increasing this beyond existing rows fills empty cells "
                        "and extends additional rows with continued timestamps."
                    ),
                )
            )
        with g3:
            use_seed = st.checkbox("Use reproducible random seed", key="gen_use_seed")
            seed = (
                int(st.number_input("Random seed", min_value=0, step=1, key="gen_seed"))
                if use_seed
                else None
            )
        with g4:
            ts_mode = st.selectbox(
                "Timestamp handling",
                options=["existing", "fill_missing", "generate"],
                format_func=lambda m: {
                    "existing": "Preserve existing timestamps",
                    "fill_missing": "Fill missing timestamps",
                    "generate": "Auto-generate timestamps",
                }[m],
                key="gen_ts_mode",
            )

        t1, t2, t3 = st.columns(3)
        with t1:
            start_date = st.date_input(
                "Start date (for generated/appended timestamps)",
                format="DD/MM/YYYY",
                key="gen_start_date",
            )
        with t2:
            start_time = st.time_input("Start time", key="gen_start_time")
        with t3:
            iv_col, unit_col = st.columns(2)
            with iv_col:
                interval_value = int(
                    st.number_input("Timestamp interval", min_value=1, step=1, key="gen_interval_val")
                )
            with unit_col:
                interval_unit = st.selectbox(
                    "Unit",
                    options=list(DEFAULT_INTERVAL_UNITS.keys()),
                    key="gen_interval_unit",
                )

        start_dt = datetime.combine(start_date, start_time)
        ensure_distinct_stats = st.checkbox(
            "Ensure distinct Average, Minimum, and Maximum across multiple sensors of the same type",
            key="gen_distinct_stats",
            help=(
                "When enabled, each Temperature column gets a different Min, Max, and Average from other "
                "Temperature columns, and each Humidity column gets a different Min, Max, and Average from "
                "other Humidity columns, while staying strictly inside your configured bounds."
            ),
        )
        use_avg_diff = st.checkbox(
            "Set target difference between Min & Max sensor averages across all Temperature and Humidity columns",
            key="gen_use_avg_diff",
        )
        temp_avg_diff: Optional[float] = None
        hum_avg_diff: Optional[float] = None
        if use_avg_diff:
            ad1, ad2 = st.columns(2)
            with ad1:
                temp_avg_diff = float(
                    st.number_input(
                        "Target Temp Avg Difference (Max Avg − Min Avg, °C)",
                        min_value=0.0,
                        step=0.1,
                        key="gen_temp_avg_diff",
                        help="Target spread between the lowest and highest Temperature column averages.",
                    )
                )
            with ad2:
                hum_avg_diff = float(
                    st.number_input(
                        "Target Humidity Avg Difference (Max Avg − Min Avg, %)",
                        min_value=0.0,
                        step=0.5,
                        key="gen_hum_avg_diff",
                        help="Target spread between the lowest and highest Humidity column averages.",
                    )
                )

        st.caption(
            "Output format: **Date** `dd/mm/yyyy` · **Time** `hh:mm` (separate columns when mapped) "
            "· **Data** `vv.v` · **Auto-saved to SQLite**"
        )

        # Persist every update automatically into SQLite so settings survive across sessions
        gen_payload = {
            "operation_mode": operation_mode,
            "row_count": row_count,
            "seed": seed,
            "timestamp_mode": ts_mode,
            "interval_value": interval_value,
            "interval_unit": interval_unit,
            "start_timestamp": start_dt.strftime("%Y-%m-%d %H:%M:%S"),
            "ensure_distinct_column_stats": ensure_distinct_stats,
            "use_avg_diff": use_avg_diff,
            "temp_avg_diff": float(st.session_state.get("gen_temp_avg_diff", 1.0)),
            "hum_avg_diff": float(st.session_state.get("gen_hum_avg_diff", 3.0)),
        }
        _persist_session_settings(store, existing_configs, gen_payload)

        with st.expander("Save Current Settings as Named SQLite Profile", expanded=False):
            p_col1, p_col2 = st.columns([3, 1])
            with p_col1:
                profile_name = st.text_input("Profile name", value="default_strict_profile")
            with p_col2:
                st.write("")
                st.write("")
                if st.button("Save Profile to SQLite", use_container_width=True):
                    prof = GenerationProfile(
                        name=profile_name,
                        operation_mode=operation_mode,
                        row_count=row_count,
                        seed=seed,
                        timestamp_mode=ts_mode,
                        interval_value=interval_value,
                        interval_unit=interval_unit,
                        start_timestamp=start_dt.strftime("%Y-%m-%d %H:%M:%S"),
                        date_format="dd/mm/yyyy",
                        time_format="hh:mm",
                        ensure_distinct_column_stats=ensure_distinct_stats,
                        sensors=active_configs,
                    )
                    store.save_profile(prof)
                    st.success(f"Saved profile '{prof.name}' to SQLite.")

        if st.button("Generate & Validate Synthetic Readings", type="primary", use_container_width=True):
            try:
                result = run_workbook_generation(
                    workbook_bytes=wb_bytes,
                    sheet_name=sheet_name,
                    header_row=header_row,
                    operation_mode=operation_mode,
                    sensor_configs=active_configs,
                    row_count=row_count,
                    timestamp_column=timestamp_column,
                    date_column=date_column,
                    time_column=time_column,
                    timestamp_mode=ts_mode,
                    start_timestamp=start_dt,
                    interval_value=interval_value,
                    interval_unit=interval_unit,
                    date_format="dd/mm/yyyy",
                    time_format="hh:mm",
                    seed=seed,
                    is_xlsm=is_xlsm,
                    ensure_distinct_column_stats=ensure_distinct_stats,
                    temp_avg_diff=temp_avg_diff,
                    hum_avg_diff=hum_avg_diff,
                )
                st.session_state["pipeline_result"] = result
            except Exception as exc:
                st.error(f"Generation failed: {exc}")
                return

    # ------------------------------------------------------------------
    # Step 5 — Preview, Validate & Export
    # ------------------------------------------------------------------
    result: Optional[PipelineResult] = st.session_state.get("pipeline_result")
    if result is None:
        return

    _render_step_header("STEP 5", "Preview, Validation & Export")

    v1, v2, v3 = st.columns(3)
    v1.success("Strict Range Validation: PASSED" if result.export_outcome.all_passed else "Validation Issues Detected")
    v2.info("Original Workbook Preservation: ENABLED")
    v3.warning("Synthetic Dataset Notice: Generated values are synthetic, not physical measurements.")

    # Overall Min, Max, Average & Difference Summary across all Temperature and Humidity columns
    group_summary_rows = []
    for s_type, label, unit in [("temperature", "Temperature (All Columns)", "°C"), ("humidity", "Humidity (All Columns)", "%")]:
        group_vals: List[float] = []
        col_avgs: List[float] = []
        for s_res in result.sensor_results.values():
            if s_res.sensor_type == s_type and s_res.values:
                group_vals.extend(s_res.values)
                col_avgs.append(sum(s_res.values) / len(s_res.values))
        if group_vals:
            ov_min = min(group_vals)
            ov_max = max(group_vals)
            ov_avg = sum(group_vals) / len(group_vals)
            min_col_avg = min(col_avgs)
            max_col_avg = max(col_avgs)
            group_summary_rows.append(
                {
                    "Sensor Group": label,
                    f"Overall Min ({unit})": round(ov_min, 2),
                    f"Overall Max ({unit})": round(ov_max, 2),
                    f"Overall Average ({unit})": round(ov_avg, 2),
                    f"Max − Min Diff ({unit})": round(ov_max - ov_min, 2),
                    f"Min Sensor Avg ({unit})": round(min_col_avg, 2),
                    f"Max Sensor Avg ({unit})": round(max_col_avg, 2),
                    f"Avg Diff (Max Avg − Min Avg) ({unit})": round(max_col_avg - min_col_avg, 2),
                }
            )
    if group_summary_rows:
        st.subheader("Overall Temperature & Humidity Summary (All Columns Combined)")
        st.dataframe(pd.DataFrame(group_summary_rows), use_container_width=True)

    summary_rows = []
    for name, rep in result.export_outcome.validation_reports.items():
        summary_rows.append(
            {
                "Sensor": name,
                "Status": "PASS" if rep.passed else "FAIL",
                "Rows Written": rep.count,
                "Permitted Min": rep.lower_bound,
                "Observed Min": rep.observed_min,
                "Observed Mean": rep.observed_mean,
                "Observed Max": rep.observed_max,
                "Permitted Max": rep.upper_bound,
                "Max Step Δ": rep.max_step_change,
                "Boundary Hits": rep.boundary_hits_count,
                "Notes": "; ".join(rep.messages),
            }
        )
    st.subheader("Validation Report (Verified After Reopening Exported Workbook)")
    st.dataframe(pd.DataFrame(summary_rows), use_container_width=True)

    st.subheader("Interactive Visualizations")
    for cfg in active_configs:
        s_res = result.sensor_results[cfg.column_name]
        fig_ts = build_sensor_timeseries_chart(
            config=cfg,
            values=s_res.values,
            timestamps=result.timestamps,
            effective_targets=s_res.effective_targets,
        )
        st.plotly_chart(fig_ts, use_container_width=True)

        c_hist, c_corr = st.columns(2)
        with c_hist:
            fig_hist = build_step_change_histogram(
                values=s_res.values,
                column_name=cfg.column_name,
                max_change=cfg.max_change,
            )
            st.plotly_chart(fig_hist, use_container_width=True)

        if (
            cfg.sensor_type == "humidity"
            and cfg.paired_temp_column
            and cfg.paired_temp_column in result.sensor_results
        ):
            with c_corr:
                t_res = result.sensor_results[cfg.paired_temp_column]
                fig_scatter = build_correlation_scatter(
                    temp_name=cfg.paired_temp_column,
                    temp_values=t_res.values,
                    hum_name=cfg.column_name,
                    hum_values=s_res.values,
                )
                st.plotly_chart(fig_scatter, use_container_width=True)

    st.subheader("Exported Workbook Preview")
    exported_wb = load_workbook_from_source(result.export_outcome.workbook_bytes, keep_vba=is_xlsm)
    exported_insp = inspect_worksheet(exported_wb, result.sheet_name, header_row=result.inspection.header_row)
    exported_df = read_sheet_preview(exported_wb, result.sheet_name, exported_insp, max_rows=100)
    st.dataframe(
        _format_preview_dataframe(
            exported_df,
            date_column=date_column,
            time_column=time_column,
            timestamp_column=timestamp_column,
            sensor_configs=active_configs,
        ),
        use_container_width=True,
    )

    orig_stem = Path(st.session_state["workbook_name"] or "output.xlsx").stem
    ext = ".xlsm" if is_xlsm else ".xlsx"
    mime = (
        "application/vnd.ms-excel.sheet.macroEnabled.12"
        if is_xlsm
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    report_json = json.dumps(
        summarize_validation_reports(result.export_outcome.validation_reports),
        indent=2,
    )

    dl1, dl2 = st.columns(2)
    with dl1:
        st.download_button(
            label=f"Download Completed Workbook ({orig_stem}_generated{ext})",
            data=result.export_outcome.workbook_bytes,
            file_name=f"{orig_stem}_generated{ext}",
            mime=mime,
            type="primary",
            use_container_width=True,
        )
    with dl2:
        st.download_button(
            label="Download Validation Report (.json)",
            data=report_json,
            file_name=f"{orig_stem}_validation_report.json",
            mime="application/json",
            use_container_width=True,
        )


def _render_batch_workflow(store: SQLiteSettingsStore) -> None:
    _render_step_header("BATCH", "Process Multiple Workbooks")
    st.write(
        "Apply your SQLite-saved sensor configurations across multiple Excel files "
        "and download a ZIP archive of completed workbooks plus validation reports."
    )

    batch_files = st.file_uploader(
        "Upload multiple Excel workbooks",
        type=["xlsx", "xlsm"],
        accept_multiple_files=True,
        key="batch_uploader",
    )

    current_configs = list(st.session_state.get("sensor_configs", {}).values())
    if not current_configs:
        st.info("Configure sensors in the **Single Workbook Generator** tab (or apply a SQLite profile) first.")
        return

    b1, b2, b3 = st.columns(3)
    with b1:
        batch_op = st.selectbox(
            "Batch operation",
            options=OPERATION_MODES,
            format_func=lambda m: {
                "fill_empty": "Fill empty cells",
                "replace": "Replace existing values",
                "append": "Append new records",
            }[m],
            key="batch_op",
        )
    with b2:
        batch_rows = int(st.number_input("Row count (replace/append)", min_value=1, value=200, step=50, key="batch_rows"))
    with b3:
        batch_seed = int(st.number_input("Base seed", min_value=0, value=42, step=1, key="batch_seed"))

    if batch_files and st.button("Run Batch Generation", type="primary"):
        zip_buf = io.BytesIO()
        batch_summary = []

        with zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
            for idx, file_obj in enumerate(batch_files):
                raw = file_obj.getvalue()
                is_xlsm = file_obj.name.lower().endswith(".xlsm")
                wb = load_workbook_from_source(raw, keep_vba=is_xlsm)
                target_sheet = wb.sheetnames[0]
                insp = inspect_worksheet(wb, target_sheet)
                detected = auto_detect_mapping(insp)
                available_names = {c.name for c in insp.columns}
                applicable = [c for c in current_configs if c.column_name in available_names]

                if not applicable:
                    batch_summary.append({"File": file_obj.name, "Status": "SKIPPED (no matching columns)"})
                    continue

                res = run_workbook_generation(
                    workbook_bytes=raw,
                    sheet_name=target_sheet,
                    header_row=insp.header_row,
                    operation_mode=batch_op,
                    sensor_configs=applicable,
                    row_count=batch_rows,
                    timestamp_column=detected.timestamp_column,
                    date_column=detected.date_column,
                    time_column=detected.time_column,
                    timestamp_mode="existing",
                    date_format="dd/mm/yyyy",
                    time_format="hh:mm",
                    seed=batch_seed + idx * 1000,
                    is_xlsm=is_xlsm,
                    ensure_distinct_column_stats=bool(st.session_state.get("gen_distinct_stats", True)),
                )
                stem = Path(file_obj.name).stem
                ext = ".xlsm" if is_xlsm else ".xlsx"
                zf.writestr(f"{stem}_generated{ext}", res.export_outcome.workbook_bytes)
                zf.writestr(
                    f"{stem}_validation.json",
                    json.dumps(summarize_validation_reports(res.export_outcome.validation_reports), indent=2),
                )
                batch_summary.append(
                    {
                        "File": file_obj.name,
                        "Sheet": target_sheet,
                        "Status": "PASS" if res.export_outcome.all_passed else "FAIL",
                        "Rows": res.export_outcome.written_rows_count,
                    }
                )

        st.dataframe(pd.DataFrame(batch_summary), use_container_width=True)
        st.download_button(
            label="Download Batch Results (.zip)",
            data=zip_buf.getvalue(),
            file_name="batch_generated_workbooks.zip",
            mime="application/zip",
            type="primary",
        )


def _render_door_study_workflow(store: SQLiteSettingsStore) -> None:
    _render_step_header("DOOR STUDY", "Chamber Door Open / Close Simulation")
    st.caption(
        "Simulate realistic temperature & humidity excursions when chamber doors open and close — "
        "negative/cold chambers warm toward room temperature, hot chambers cool toward room temperature "
        "and recover to SV over your configured recovery time, and humidity supports spike-high-then-recover profiles."
    )

    # Hydrate saved Door Study settings from SQLite once per session
    if not st.session_state.get("_door_hydrated"):
        saved_door = store.load_kv("door_study_settings")
        if saved_door:
            for k, v in saved_door.items():
                if k == "door_start_date" and isinstance(v, str):
                    try:
                        st.session_state[k] = datetime.strptime(v, "%Y-%m-%d").date()
                    except ValueError:
                        pass
                elif k == "door_start_time" and isinstance(v, str):
                    try:
                        st.session_state[k] = datetime.strptime(v, "%H:%M:%S").time()
                    except ValueError:
                        pass
                elif k == "door_events_df" and isinstance(v, list):
                    st.session_state["door_events_rows"] = v
                else:
                    st.session_state[k] = v
        st.session_state["_door_hydrated"] = True

    CHAMBER_PRESETS = {
        "❄️ Deep Freezer (-20°C)": {
            "temp_sv": -20.0,
            "temp_var": 1.0,
            "room_temp": 25.0,
            "temp_rate": 0.22,
            "temp_rec_min": 6.0,
            "temp_rec_max": 10.0,
            "hum_sv": 70.0,
            "hum_var": 3.0,
            "room_hum": 50.0,
            "hum_beh": "spike_high",
            "hum_peak_min": 82.0,
            "hum_peak_max": 87.0,
            "hum_rec_min": 5.0,
            "hum_rec_max": 8.0,
        },
        "🌡️ Hot Chamber (+40°C / 75% RH)": {
            "temp_sv": 40.0,
            "temp_var": 1.0,
            "room_temp": 25.0,
            "temp_rate": 0.25,
            "temp_rec_min": 2.0,
            "temp_rec_max": 4.0,
            "hum_sv": 75.0,
            "hum_var": 3.0,
            "room_hum": 50.0,
            "hum_beh": "drop_then_spike",
            "hum_peak_min": 82.0,
            "hum_peak_max": 87.0,
            "hum_rec_min": 2.0,
            "hum_rec_max": 4.0,
        },
        "🧊 Cold Room (+5°C / 70% RH)": {
            "temp_sv": 5.0,
            "temp_var": 1.0,
            "room_temp": 25.0,
            "temp_rate": 0.20,
            "temp_rec_min": 3.0,
            "temp_rec_max": 6.0,
            "hum_sv": 70.0,
            "hum_var": 3.0,
            "room_hum": 50.0,
            "hum_beh": "spike_high",
            "hum_peak_min": 82.0,
            "hum_peak_max": 87.0,
            "hum_rec_min": 3.0,
            "hum_rec_max": 6.0,
        },
    }

    with st.container(border=True):
        p_col, btn_col = st.columns([3, 1])
        with p_col:
            selected_preset = st.selectbox(
                "Quick Chamber Preset",
                options=list(CHAMBER_PRESETS.keys()),
                index=0,
                key="door_preset_choice",
            )
        with btn_col:
            st.write("")
            st.write("")
            if st.button("Apply Chamber Preset", use_container_width=True, key="door_apply_preset"):
                p = CHAMBER_PRESETS[selected_preset]
                st.session_state["door_temp_sv"] = p["temp_sv"]
                st.session_state["door_temp_var"] = p["temp_var"]
                st.session_state["door_room_temp"] = p["room_temp"]
                st.session_state["door_temp_rate"] = p["temp_rate"]
                st.session_state["door_temp_rec_min"] = p["temp_rec_min"]
                st.session_state["door_temp_rec_max"] = p["temp_rec_max"]
                st.session_state["door_hum_sv"] = p["hum_sv"]
                st.session_state["door_hum_var"] = p["hum_var"]
                st.session_state["door_room_hum"] = p["room_hum"]
                st.session_state["door_hum_beh"] = p["hum_beh"]
                st.session_state["door_hum_peak_min"] = p["hum_peak_min"]
                st.session_state["door_hum_peak_max"] = p["hum_peak_max"]
                st.session_state["door_hum_rec_min"] = p["hum_rec_min"]
                st.session_state["door_hum_rec_max"] = p["hum_rec_max"]
                st.rerun()

        _ensure_widget_default("door_start_date", datetime(2026, 1, 1).date())
        _ensure_widget_default("door_start_time", datetime(2026, 1, 1, 9, 0, 0).time())
        _ensure_widget_default("door_row_count", 90)
        _ensure_widget_default("door_interval_val", 1)
        _ensure_widget_default("door_interval_unit", "minutes")
        _ensure_widget_default("door_num_temp", 2)
        _ensure_widget_default("door_num_hum", 2)
        _ensure_widget_default("door_decimals", 1)
        _ensure_widget_default("door_seed", 42)
        _ensure_widget_default("door_include_status", True)

        c1, c2, c3, c4, c5 = st.columns(5)
        with c1:
            d_start_date = st.date_input("Start Date", format="DD/MM/YYYY", key="door_start_date")
        with c2:
            d_start_time = st.time_input("Start Time", key="door_start_time")
        with c3:
            d_rows = int(st.number_input("Number of Readings", min_value=5, max_value=20000, step=10, key="door_row_count"))
        with c4:
            d_iv_val = int(st.number_input("Reading Interval", min_value=1, step=1, key="door_interval_val"))
        with c5:
            d_iv_unit = st.selectbox("Interval Unit", options=["seconds", "minutes", "hours"], key="door_interval_unit")

        s1, s2, s3, s4, s5 = st.columns(5)
        with s1:
            d_n_temp = int(st.number_input("Temp Sensors", min_value=1, max_value=10, step=1, key="door_num_temp"))
        with s2:
            d_n_hum = int(st.number_input("Humidity Sensors", min_value=0, max_value=10, step=1, key="door_num_hum"))
        with s3:
            d_dec = int(st.number_input("Decimals (vv.v = 1)", min_value=0, max_value=4, step=1, key="door_decimals"))
        with s4:
            d_seed = int(st.number_input("Random Seed", min_value=0, step=1, key="door_seed"))
        with s5:
            d_inc_status = st.checkbox("Include Door_Status column", key="door_include_status")

    # Temperature & Humidity Chamber Parameters
    _ensure_widget_default("door_temp_sv", -20.0)
    _ensure_widget_default("door_temp_var", 1.0)
    _ensure_widget_default("door_room_temp", 25.0)
    _ensure_widget_default("door_temp_rate", 0.22)
    _ensure_widget_default("door_temp_rec_min", 2.0)
    _ensure_widget_default("door_temp_rec_max", 4.0)

    _ensure_widget_default("door_hum_sv", 70.0)
    _ensure_widget_default("door_hum_var", 3.0)
    _ensure_widget_default("door_room_hum", 50.0)
    _ensure_widget_default("door_hum_beh", "drop_then_spike")
    _ensure_widget_default("door_hum_peak_min", 82.0)
    _ensure_widget_default("door_hum_peak_max", 86.0)
    _ensure_widget_default("door_hum_rec_min", 2.0)
    _ensure_widget_default("door_hum_rec_max", 4.0)

    col_dt, col_dh = st.columns(2)
    with col_dt:
        with st.container(border=True):
            st.markdown("##### 🌡️ Temperature Chamber Physics")
            t_sv = float(st.number_input("Set Value / SV (°C)", step=1.0, key="door_temp_sv"))
            t_var = float(st.number_input("Steady Variation (± °C)", min_value=0.1, step=0.5, key="door_temp_var"))
            t_room = float(st.number_input("Room / Ambient Temp (°C)", step=1.0, key="door_room_temp"))
            t_rate = float(
                st.slider(
                    "Door-Open Excursion Speed (toward Room Temp)",
                    min_value=0.05,
                    max_value=0.80,
                    step=0.02,
                    key="door_temp_rate",
                )
            )
            tr1, tr2 = st.columns(2)
            with tr1:
                t_rec_min = float(
                    st.number_input(
                        "Min Recovery Time (min)",
                        min_value=0.5,
                        max_value=120.0,
                        step=0.5,
                        key="door_temp_rec_min",
                    )
                )
            with tr2:
                st.session_state["door_temp_rec_max"] = max(
                    t_rec_min, float(st.session_state.get("door_temp_rec_max", t_rec_min))
                )
                t_rec_max = float(
                    st.number_input(
                        "Max Recovery Time (min)",
                        min_value=t_rec_min,
                        max_value=120.0,
                        step=0.5,
                        key="door_temp_rec_max",
                        help="Dynamic range: e.g. 2 to 4 min gives each door event a different recovery time (2, 3, or 4 min).",
                    )
                )
            direction_note = (
                "Cold/Freezer mode: Temperature **rises** toward Room Temp when door opens."
                if t_sv < t_room
                else "Hot Chamber mode: Temperature **drops** toward Room Temp when door opens."
            )
            st.caption(direction_note)

    with col_dh:
        with st.container(border=True):
            st.markdown("##### 💧 Humidity Chamber Behavior")
            h_sv = float(st.number_input("Humidity SV (%)", step=1.0, key="door_hum_sv"))
            h_var = float(st.number_input("Steady Variation (± %)", min_value=0.1, step=0.5, key="door_hum_var"))
            h_room = float(st.number_input("Room Humidity (%)", min_value=5.0, max_value=95.0, step=1.0, key="door_room_hum"))
            h_beh = st.selectbox(
                "Humidity Door-Open Pattern",
                options=["drop_then_spike", "spike_high", "toward_room"],
                format_func=lambda x: {
                    "drop_then_spike": "Drop while open, Overshoot High after door closes, then Recover",
                    "spike_high": "Spike High (e.g. 70% → 85% → 70%) then Recover",
                    "toward_room": "Move toward Room Humidity then Recover",
                }[x],
                key="door_hum_beh",
            )
            hp1, hp2 = st.columns(2)
            with hp1:
                h_peak_min = float(
                    st.number_input(
                        "Min Overshoot RH (%)",
                        min_value=10.0,
                        max_value=99.0,
                        step=1.0,
                        key="door_hum_peak_min",
                    )
                )
            with hp2:
                st.session_state["door_hum_peak_max"] = max(
                    h_peak_min, float(st.session_state.get("door_hum_peak_max", h_peak_min))
                )
                h_peak_max = float(
                    st.number_input(
                        "Max Overshoot RH (%)",
                        min_value=h_peak_min,
                        max_value=99.0,
                        step=1.0,
                        key="door_hum_peak_max",
                        help="Humidity will climb to a dynamic overshoot peak in [Min, Max] after closing, then recover to SV.",
                    )
                )
            hr1, hr2 = st.columns(2)
            with hr1:
                h_rec_min = float(
                    st.number_input(
                        "Min Recovery Time (min)",
                        min_value=0.5,
                        max_value=120.0,
                        step=0.5,
                        key="door_hum_rec_min",
                    )
                )
            with hr2:
                st.session_state["door_hum_rec_max"] = max(
                    h_rec_min, float(st.session_state.get("door_hum_rec_max", h_rec_min))
                )
                h_rec_max = float(
                    st.number_input(
                        "Max Recovery Time (min)",
                        min_value=h_rec_min,
                        max_value=120.0,
                        step=0.5,
                        key="door_hum_rec_max",
                    )
                )

    # Multiple Door Open / Close Events Editor
    with st.container(border=True):
        st.markdown("##### 🚪 Door Open / Close Events (Add Multiple with Different Intervals)")
        start_dt = datetime.combine(d_start_date, d_start_time)
        if "door_events_rows" not in st.session_state:
            ev1_open = start_dt + timedelta(minutes=10)
            ev1_close = ev1_open + timedelta(minutes=2)
            ev2_open = start_dt + timedelta(minutes=35)
            ev2_close = ev2_open + timedelta(minutes=5)
            st.session_state["door_events_rows"] = [
                {
                    "Open Date (dd/mm/yyyy)": ev1_open.strftime("%d/%m/%Y"),
                    "Open Time (HH:MM)": ev1_open.strftime("%H:%M"),
                    "Close Date (dd/mm/yyyy)": ev1_close.strftime("%d/%m/%Y"),
                    "Close Time (HH:MM)": ev1_close.strftime("%H:%M"),
                },
                {
                    "Open Date (dd/mm/yyyy)": ev2_open.strftime("%d/%m/%Y"),
                    "Open Time (HH:MM)": ev2_open.strftime("%H:%M"),
                    "Close Date (dd/mm/yyyy)": ev2_close.strftime("%d/%m/%Y"),
                    "Close Time (HH:MM)": ev2_close.strftime("%H:%M"),
                },
            ]

        events_df = pd.DataFrame(st.session_state["door_events_rows"])
        edited_events_df = st.data_editor(
            events_df,
            num_rows="dynamic",
            use_container_width=True,
            key="door_events_editor",
        )

    # Persist Door Study configuration to SQLite
    door_snapshot = {
        "door_start_date": d_start_date.strftime("%Y-%m-%d"),
        "door_start_time": d_start_time.strftime("%H:%M:%S"),
        "door_row_count": d_rows,
        "door_interval_val": d_iv_val,
        "door_interval_unit": d_iv_unit,
        "door_num_temp": d_n_temp,
        "door_num_hum": d_n_hum,
        "door_decimals": d_dec,
        "door_seed": d_seed,
        "door_include_status": d_inc_status,
        "door_temp_sv": t_sv,
        "door_temp_var": t_var,
        "door_room_temp": t_room,
        "door_temp_rate": t_rate,
        "door_temp_rec_min": t_rec_min,
        "door_temp_rec_max": t_rec_max,
        "door_hum_sv": h_sv,
        "door_hum_var": h_var,
        "door_room_hum": h_room,
        "door_hum_beh": h_beh,
        "door_hum_peak_min": h_peak_min,
        "door_hum_peak_max": h_peak_max,
        "door_hum_rec_min": h_rec_min,
        "door_hum_rec_max": h_rec_max,
        "door_events_df": edited_events_df.dropna(how="all").to_dict(orient="records"),
    }
    store.save_kv("door_study_settings", door_snapshot)

    if st.button("Generate Door Open/Close Study", type="primary", use_container_width=True, key="run_door_study_btn"):
        try:
            parsed_events: List[DoorEvent] = []
            for row_idx, row in edited_events_df.dropna(how="all").iterrows():
                o_date = str(row.get("Open Date (dd/mm/yyyy)", "")).strip()
                o_time = str(row.get("Open Time (HH:MM)", "")).strip()
                c_date = str(row.get("Close Date (dd/mm/yyyy)", "")).strip()
                c_time = str(row.get("Close Time (HH:MM)", "")).strip()
                if not (o_date and o_time and c_date and c_time):
                    continue
                open_dt = datetime.strptime(f"{o_date} {o_time}", "%d/%m/%Y %H:%M")
                close_dt = datetime.strptime(f"{c_date} {c_time}", "%d/%m/%Y %H:%M")
                parsed_events.append(DoorEvent(open_dt=open_dt, close_dt=close_dt))

            iv_sec = d_iv_val * DEFAULT_INTERVAL_UNITS.get(d_iv_unit, 60)
            study_cfg = DoorStudyConfig(
                start_dt=start_dt,
                row_count=d_rows,
                interval_seconds=iv_sec,
                temp_sv=t_sv,
                temp_variation=t_var,
                room_temp=t_room,
                temp_excursion_intensity=t_rate,
                temp_recovery_minutes=t_rec_min,
                temp_recovery_max_minutes=t_rec_max,
                hum_sv=h_sv,
                hum_variation=h_var,
                room_hum=h_room,
                hum_behavior=h_beh,
                hum_peak_target=h_peak_min,
                hum_peak_max_target=h_peak_max,
                hum_recovery_minutes=h_rec_min,
                hum_recovery_max_minutes=h_rec_max,
                num_temp_sensors=d_n_temp,
                num_hum_sensors=d_n_hum,
                decimals=d_dec,
                seed=d_seed,
            )
            study_res = generate_door_study(study_cfg, parsed_events)
            excel_bytes = export_door_study_to_excel(
                study_res,
                study_cfg,
                include_door_status=d_inc_status,
                date_format="dd/mm/yyyy",
                time_format="hh:mm",
            )
            st.session_state["door_study_result"] = (study_cfg, study_res, excel_bytes)
        except Exception as exc:
            st.error(f"Door Study generation failed: {exc}")
            return

    door_bundle = st.session_state.get("door_study_result")
    if door_bundle is None:
        return

    study_cfg, study_res, excel_bytes = door_bundle
    st.subheader("Door Study Results & Excursion Charts")

    st.plotly_chart(
        build_door_study_chart(
            timestamps=study_res.timestamps,
            series_dict=study_res.temp_series,
            title=f"Temperature Response (SV {study_cfg.temp_sv}°C · Room {study_cfg.room_temp}°C)",
            y_title="Temperature (°C)",
            set_value=study_cfg.temp_sv,
            room_value=study_cfg.room_temp,
            events=study_res.events,
            is_temperature=True,
        ),
        use_container_width=True,
    )

    if study_res.hum_series:
        st.plotly_chart(
            build_door_study_chart(
                timestamps=study_res.timestamps,
                series_dict=study_res.hum_series,
                title=f"Humidity Response (SV {study_cfg.hum_sv}% · Pattern: {study_cfg.hum_behavior})",
                y_title="Relative Humidity (%)",
                set_value=study_cfg.hum_sv,
                room_value=study_cfg.room_hum,
                events=study_res.events,
                is_temperature=False,
            ),
            use_container_width=True,
        )

    preview_dict: Dict[str, object] = {
        "Date": [ts.strftime("%d/%m/%Y") for ts in study_res.timestamps],
        "Time": [ts.strftime("%H:%M") for ts in study_res.timestamps],
    }
    if d_inc_status:
        preview_dict["Door_Status"] = study_res.door_states
    for col_name, vals in study_res.temp_series.items():
        preview_dict[col_name] = [f"{v:.{study_cfg.decimals}f}" for v in vals]
    for col_name, vals in study_res.hum_series.items():
        preview_dict[col_name] = [f"{v:.{study_cfg.decimals}f}" for v in vals]

    st.subheader("Generated Door Study Preview")
    st.dataframe(pd.DataFrame(preview_dict).head(200), use_container_width=True)

    st.download_button(
        label="Download Door Open/Close Study (.xlsx)",
        data=excel_bytes,
        file_name="door_open_close_study.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )


if __name__ == "__main__":
    main()
