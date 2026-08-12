# -*- coding: utf-8 -*-
from __future__ import annotations

import io
import threading

import pandas as pd
import streamlit as st

from money_trader_core import (
    AppConfig,
    BIST_SYMBOLS,
    DATA_MODES,
    MTFAggregator,
    ScannerService,
    TIMEFRAMES,
)

st.set_page_config(
    page_title="Money Trader v2.1",
    page_icon="💹",
    layout="wide",
)

st.title("💹 Money Trader — Akıllı BIST Fırsat Motoru v2.1")
st.caption("BIST çoklu zaman dilimi teknik fırsat tarayıcısı")

# -----------------------------
# Sidebar
# -----------------------------
st.sidebar.header("Tarama Ayarları")

mode = st.sidebar.selectbox(
    "Veri Modu",
    options=list(DATA_MODES.keys()),
    format_func=lambda x: DATA_MODES[x],
    index=0,
)

timeframes = st.sidebar.multiselect(
    "Zaman Dilimleri",
    options=list(TIMEFRAMES.keys()),
    default=["1h", "4h", "1d"],
    format_func=lambda x: TIMEFRAMES[x]["label"],
)

symbol_mode = st.sidebar.radio(
    "Hisse Listesi",
    ["Özel Liste", "BIST Tüm"],
    horizontal=True,
)

default_symbols = "ASELS,THYAO,EREGL"
symbol_text = st.sidebar.text_area(
    "Hisse Kodları (virgülle ayır)",
    value=default_symbols,
    height=110,
    disabled=(symbol_mode == "BIST Tüm"),
)

only_candidates = st.sidebar.checkbox("Sadece adayları göster", value=True)
hide_high_risk = st.sidebar.checkbox("Yüksek riski gizle", value=True)

if symbol_mode == "BIST Tüm":
    symbols = list(BIST_SYMBOLS)
else:
    symbols = []
    seen = set()
    for raw in symbol_text.replace("\n", ",").split(","):
        sym = raw.strip().upper().removesuffix(".IS")
        if sym and sym not in seen:
            seen.add(sym)
            symbols.append(sym)

st.sidebar.caption(f"Seçili hisse: {len(symbols)}")

if not timeframes:
    st.warning("En az bir zaman dilimi seçmelisin.")
    st.stop()

# -----------------------------
# Session state
# -----------------------------
if "detail_results" not in st.session_state:
    st.session_state.detail_results = []
if "summary_results" not in st.session_state:
    st.session_state.summary_results = []

# -----------------------------
# Scan
# -----------------------------
if st.button("🚀 Analiz Başlat", type="primary", use_container_width=True):
    if not symbols:
        st.warning("Analiz için en az bir hisse kodu gir.")
    else:
        config = AppConfig(
            data_modes=[mode],
            timeframes=timeframes,
            only_candidates=only_candidates,
            hide_high_risk=hide_high_risk,
            max_workers=4,
            chunk_size=20,
        )

        service = ScannerService(config)
        progress_bar = st.progress(0)
        status_box = st.empty()
        stats_box = st.empty()

        def progress(info: dict):
            pct = max(0, min(100, int(round(float(info.get("percent", 0))))))
            progress_bar.progress(pct)
            status_box.info(
                f'{info.get("phase", "Çalışıyor")} — {info.get("message", "")}'
            )
            stats_box.caption(
                f'İşlenen: {info.get("processed", 0)}/{info.get("total", len(symbols))} · '
                f'Aday: {info.get("candidates", 0)}'
            )

        stop_event = threading.Event()
        pause_event = threading.Event()

        try:
            details = service.scan(
                symbols=symbols,
                progress=progress,
                stop_event=stop_event,
                pause_event=pause_event,
            )
            summary = MTFAggregator.summarize(details)

            st.session_state.detail_results = details
            st.session_state.summary_results = summary

            progress_bar.progress(100)
            status_box.success(
                f"Tarama tamamlandı. {len(details)} periyot sonucu, "
                f"{len(summary)} hisse özeti üretildi."
            )
        except Exception as exc:
            st.error(f"Tarama sırasında hata oluştu: {exc}")

details = st.session_state.detail_results
summary = st.session_state.summary_results

# -----------------------------
# Results
# -----------------------------
if summary:
    st.subheader("🏆 Çoklu Zaman Dilimi Özeti")

    summary_df = pd.DataFrame(summary)

    preferred = [
        "symbol",
        "data_mode_label",
        "decision",
        "grade",
        "smart_score",
        "dominant_direction",
        "mtf_score",
        "mtf_alignment",
        "opportunity",
        "earlyness",
        "confidence",
        "quality",
        "risk",
        "relative_volume",
        "best_timeframe",
        "best_stage",
        "best_action",
        "momentum_chain",
    ]
    visible = [c for c in preferred if c in summary_df.columns]
    display_df = summary_df[visible].copy()

    rename = {
        "symbol": "Hisse",
        "data_mode_label": "Mod",
        "decision": "Karar",
        "grade": "Not",
        "smart_score": "Akıllı Skor",
        "dominant_direction": "Yön",
        "mtf_score": "MTF Skor",
        "mtf_alignment": "MTF Uyum %",
        "opportunity": "Fırsat",
        "earlyness": "Erkenlik",
        "confidence": "Güven",
        "quality": "Kalite",
        "risk": "Risk",
        "relative_volume": "Rel. Hacim",
        "best_timeframe": "En İyi Periyot",
        "best_stage": "Aşama",
        "best_action": "Eylem",
        "momentum_chain": "Momentum Zinciri",
    }
    display_df = display_df.rename(columns=rename)

    st.dataframe(
        display_df,
        use_container_width=True,
        hide_index=True,
        height=520,
    )

    # Excel export
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        pd.DataFrame(summary).to_excel(
            writer, sheet_name="MTF Özet", index=False
        )
        pd.DataFrame(details).to_excel(
            writer, sheet_name="Detay", index=False
        )

    st.download_button(
        "📥 Excel Raporunu İndir",
        data=output.getvalue(),
        file_name="money_trader_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    # Single-symbol drilldown
    st.subheader("🔎 Hisse Detayı")
    selected_symbol = st.selectbox(
        "Hisse seç",
        options=[row["symbol"] for row in summary],
    )

    symbol_rows = [r for r in details if r.get("symbol") == selected_symbol]
    if symbol_rows:
        detail_df = pd.DataFrame(symbol_rows)
        cols = [
            c for c in [
                "timeframe_label",
                "direction",
                "stage",
                "entry_action",
                "opportunity_score",
                "earlyness_score",
                "confidence",
                "quality",
                "risk",
                "relative_volume",
                "rsi",
                "adx",
                "regime",
            ]
            if c in detail_df.columns
        ]
        st.dataframe(
            detail_df[cols],
            use_container_width=True,
            hide_index=True,
        )
else:
    st.info(
        "Ayarlarını seçip **Analiz Başlat** butonuna bas. "
        "İlk test için 3–10 hisse ile başlamanı öneririm."
    )
