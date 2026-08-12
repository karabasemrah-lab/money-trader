# -*- coding: utf-8 -*-
"""
MONEY TRADER — AKILLI BIST FIRSAT MOTORU v2.1
============================================

Temiz mimari:
- AppConfig      : ayarların kalıcı saklanması
- MarketData     : toplu Yahoo Finance indirme ve önbellek
- SignalEngine   : teknik motorlar ve periyot bazlı skorlar
- MTFAggregator  : hisse başına çoklu zaman dilimi özeti
- ExcelReporter  : dört sayfalı Excel raporu
- ScannerApp     : kaydırılabilir profesyonel Tkinter arayüzü

Skorlar başarı ihtimali değildir. Teknik önceliklendirme amacı taşır.
"""

from __future__ import annotations

import json
import math
import threading
import time
import warnings
from dataclasses import dataclass, field, asdict
from datetime import datetime, time as dt_time
from pathlib import Path
from typing import Any, Callable, Iterable
from zoneinfo import ZoneInfo

import numpy as np
import pandas as pd
import yfinance as yf


warnings.filterwarnings("ignore")

APP_TITLE = "MONEY TRADER — AKILLI BIST FIRSAT MOTORU v2"
APP_VERSION = "2.1"
BIST_TZ = ZoneInfo("Europe/Istanbul")
SETTINGS_FILE = Path.home() / ".money_trader_v2_settings.json"

BIST_SYMBOLS = ['A1CAP', 'A1YEN', 'AAGYO', 'ACSEL', 'ADEL', 'ADESE', 'ADGYO', 'AEFES', 'AFYON', 'AGESA', 'AGHOL', 'AGROT', 'AGYO', 'AHGAZ', 'AHSGY', 'AKBNK', 'AKCNS', 'AKENR', 'AKFGY', 'AKFIS', 'AKFYE', 'AKGRT', 'AKHAN', 'AKMGY', 'AKSA', 'AKSEN', 'AKSGY', 'AKSUE', 'AKYHO', 'ALARK', 'ALBRK', 'ALCAR', 'ALCTL', 'ALFAS', 'ALGYO', 'ALKA', 'ALKIM', 'ALKLC', 'ALTIN', 'ALTNY', 'ALVES', 'ANELE', 'ANGEN', 'ANHYT', 'ANSGR', 'ARASE', 'ARCLK', 'ARDYZ', 'ARENA', 'ARFYE', 'ARMGD', 'ARSAN', 'ARTMS', 'ARZUM', 'ASELS', 'ASGYO', 'ASTOR', 'ASUZU', 'ATAGY', 'ATAKP', 'ATATP', 'ATATR', 'ATEKS', 'ATLAS', 'ATSYH', 'AVGYO', 'AVHOL', 'AVOD', 'AVPGY', 'AVTUR', 'AYCES', 'AYDEM', 'AYEN', 'AYES', 'AYGAZ', 'AZTEK', 'BAGFS', 'BAHKM', 'BAKAB', 'BALAT', 'BALSU', 'BANVT', 'BARMA', 'BASCM', 'BASGZ', 'BAYRK', 'BEGYO', 'BERA', 'BESLR', 'BESTE', 'BETAE', 'BEYAZ', 'BFREN', 'BIENY', 'BIGCH', 'BIGEN', 'BIGTK', 'BIMAS', 'BINBN', 'BINHO', 'BIOEN', 'BIZIM', 'BJKAS', 'BLCYT', 'BLUME', 'BMSCH', 'BMSTL', 'BNTAS', 'BOBET', 'BORLS', 'BORSK', 'BOSSA', 'BRISA', 'BRKO', 'BRKSN', 'BRKVY', 'BRLSM', 'BRMEN', 'BRSAN', 'BRYAT', 'BSOKE', 'BTCIM', 'BUCIM', 'BULGS', 'BURCE', 'BURVA', 'BVSAN', 'BYDNR', 'CANTE', 'CASA', 'CATES', 'CCOLA', 'CELHA', 'CEMAS', 'CEMTS', 'CEMZY', 'CEOEM', 'CGCAM', 'CIMSA', 'CLEBI', 'CMBTN', 'CMENT', 'CONSE', 'COSMO', 'CRDFA', 'CRFSA', 'CUSAN', 'CVKMD', 'CWENE', 'DAGI', 'DAPGM', 'DARDL', 'DCTTR', 'DENGE', 'DERHL', 'DERIM', 'DESA', 'DESPC', 'DEVA', 'DGATE', 'DGGYO', 'DGNMO', 'DIRIT', 'DITAS', 'DMLKTG', 'DMRGD', 'DMSAS', 'DNISI', 'DOAS', 'DOCO', 'DOFER', 'DOFRB', 'DOGUB', 'DOHOL', 'DOKTA', 'DSTKF', 'DUNYH', 'DURDO', 'DURKN', 'DYOBY', 'DZGYO', 'EBEBK', 'ECILC', 'ECOGR', 'ECZYT', 'EDATA', 'EDIP', 'EFOR', 'EGEEN', 'EGEGY', 'EGEPO', 'EGGUB', 'EGPRO', 'EGSER', 'EKDMR', 'EKGYO', 'EKIM', 'EKIZ', 'EKOS', 'EKSUN', 'ELITE', 'EMKEL', 'EMNIS', 'EMPAE', 'ENDAE', 'ENERY', 'ENJSA', 'ENKAI', 'ENPRA', 'ENSRI', 'ENTRA', 'EPLAS', 'ERBOS', 'ERCB', 'EREGL', 'ERSU', 'ESCAR', 'ESCOM', 'ESEN', 'ETILR', 'ETYAT', 'EUHOL', 'EUKYO', 'EUPWR', 'EUREN', 'EUYO', 'EYGYO', 'FADE', 'FENER', 'FLAP', 'FMIZP', 'FONET', 'FORMT', 'FORTE', 'FRIGO', 'FRMPL', 'FROTO', 'FZLGY', 'GARAN', 'GARFA', 'GATEG', 'GEDIK', 'GEDZA', 'GENIL', 'GENKM', 'GENTS', 'GEREL', 'GESAN', 'GIPTA', 'GLBMD', 'GLCVY', 'GLRMK', 'GLRYH', 'GLYHO', 'GMTAS', 'GOKNR', 'GOLDA', 'GOLTS', 'GOODY', 'GOZDE', 'GRNYO', 'GRSEL', 'GRTHO', 'GSDDE', 'GSDHO', 'GSRAY', 'GUBRF', 'GUNDG', 'GWIND', 'GZNMI', 'HALKB', 'HATEK', 'HATSN', 'HDFGS', 'HEDEF', 'HEKTS', 'HKTM', 'HLGYO', 'HOROZ', 'HRKET', 'HTTBT', 'HUBVC', 'HUNER', 'HURGZ', 'ICBCT', 'ICUGS', 'IDGYO', 'IEYHO', 'IHAAS', 'IHEVA', 'IHGZT', 'IHLAS', 'IHLGM', 'IHYAY', 'IMASM', 'INDES', 'INFO', 'INGRM', 'INTEK', 'INTEM', 'INVEO', 'INVES', 'ISATR', 'ISBIR', 'ISBTR', 'ISCTR', 'ISDMR', 'ISFIN', 'ISGSY', 'ISGYO', 'ISKPL', 'ISKUR', 'ISMEN', 'ISSEN', 'ISVEA', 'ISYAT', 'IZENR', 'IZFAS', 'IZINV', 'IZMDC', 'JANTS', 'KAPLM', 'KAREL', 'KARSN', 'KARTN', 'KATMR', 'KAYSE', 'KBORU', 'KCAER', 'KCHOL', 'KENT', 'KERVN', 'KFEIN', 'KGYO', 'KIMMR', 'KLGYO', 'KLKIM', 'KLMSN', 'KLNMA', 'KLRHO', 'KLSER', 'KLSYN', 'KLYPV', 'KMPUR', 'KNFRT', 'KOCMT', 'KONKA', 'KONTR', 'KONYA', 'KOPOL', 'KORDS', 'KOTON', 'KRDMA', 'KRDMB', 'KRDMD', 'KRGYO', 'KRONT', 'KRPLS', 'KRSTL', 'KRTEK', 'KRVGD', 'KSTUR', 'KTLEV', 'KTSKR', 'KUTPO', 'KUVVA', 'KUYAS', 'KZBGY', 'KZGYO', 'LIDER', 'LIDFA', 'LILAK', 'LINK', 'LKMNH', 'LMKDC', 'LOGO', 'LRSHO', 'LUKSK', 'LXGYO', 'LYDHO', 'LYDYE', 'MAALT', 'MACKO', 'MAGEN', 'MAKIM', 'MAKTK', 'MANAS', 'MARBL', 'MARKA', 'MARMR', 'MARTI', 'MAVI', 'MCARD', 'MEDTR', 'MEGAP', 'MEGMT', 'MEKAG', 'MEPET', 'MERCN', 'MERIT', 'MERKO', 'METRO', 'MEYSU', 'MGROS', 'MHRGY', 'MIATK', 'MMCAS', 'MNDRS', 'MNDTR', 'MOBTL', 'MOGAN', 'MOPAS', 'MPARK', 'MRGYO', 'MRSHL', 'MSGYO', 'MTRKS', 'MTRYO', 'MZHLD', 'NATEN', 'NETAS', 'NETCD', 'NIBAS', 'NTGAZ', 'NTHOL', 'NUGYO', 'NUHCM', 'OBAMS', 'OBASE', 'ODAS', 'ODINE', 'OFSYM', 'ONCSM', 'ONRYT', 'ORCAY', 'ORGE', 'ORMA', 'ORZAX', 'OSMEN', 'OSTIM', 'OTKAR', 'OTTO', 'OYAKC', 'OYAYO', 'OYLUM', 'OYYAT', 'OZATD', 'OZGYO', 'OZKGY', 'OZRDN', 'OZSUB', 'OZYSR', 'PAGYO', 'PAHOL', 'PAMEL', 'PAPIL', 'PARSN', 'PASEU', 'PATEK', 'PCILT', 'PEKGY', 'PENGD', 'PENTA', 'PETKM', 'PETUN', 'PGSUS', 'PINSU', 'PKART', 'PKENT', 'PLTUR', 'PNLSN', 'PNSUT', 'POLHO', 'POLTK', 'PRDGS', 'PRKAB', 'PRKME', 'PRZMA', 'PSDTC', 'PSGYO', 'QNBFK', 'QNBTR', 'QUAGR', 'RALYH', 'RAYSG', 'REEDR', 'RGYAS', 'RNPOL', 'RODRG', 'RTALB', 'RUBNS', 'RUZYE', 'RYGYO', 'RYSAS', 'SAFKR', 'SAHOL', 'SAMAT', 'SANEL', 'SANFM', 'SANKO', 'SARAE', 'SARKY', 'SASA', 'SAYAS', 'SDTTR', 'SEGMN', 'SEGYO', 'SEKFK', 'SEKUR', 'SELEC', 'SELVA', 'SERNT', 'SEYKM', 'SILVR', 'SISE', 'SKBNK', 'SKTAS', 'SKYLP', 'SKYMD', 'SMART', 'SMRTG', 'SMRVA', 'SNGYO', 'SNICA', 'SNPAM', 'SODSN', 'SOHOE', 'SOKE', 'SOKM', 'SONME', 'SRVGY', 'SSAAT', 'SUMAS', 'SUNTK', 'SURGY', 'SUWEN', 'SVGYO', 'TABGD', 'TARKM', 'TATEN', 'TATGD', 'TAVHL', 'TBORG', 'TCELL', 'TCKRC', 'TDGYO', 'TEHOL', 'TEKTU', 'TERA', 'TEZOL', 'TGSAS', 'THYAO', 'TKFEN', 'TKNSA', 'TLMAN', 'TMPOL', 'TMSN', 'TNZTP', 'TOASO', 'TRALT', 'TRCAS', 'TRENJ', 'TRGYO', 'TRHOL', 'TRILC', 'TRMET', 'TSGYO', 'TSKB', 'TSPOR', 'TTKOM', 'TTRAK', 'TUCLK', 'TUKAS', 'TUPRS', 'TUREX', 'TURGG', 'TURSG', 'UCAYM', 'UFUK', 'ULAS', 'ULKER', 'ULUFA', 'ULUSE', 'ULUUN', 'UMPAS', 'UNLU', 'USAK', 'VAKBN', 'VAKFA', 'VAKFN', 'VAKKO', 'VANGD', 'VBTYZ', 'VERTU', 'VERUS', 'VESBE', 'VESTL', 'VKFYO', 'VKGYO', 'VKING', 'VRGYO', 'VSNMD', 'YAPRK', 'YATAS', 'YAYLA', 'YBTAS', 'YEOTK', 'YESIL', 'YGGYO', 'YIGIT', 'YKBNK', 'YKSLN', 'YONGA', 'YUNSA', 'YYAPI', 'YYLGD', 'ZEDUR', 'ZERGY', 'ZGYO', 'ZOREN', 'ZRGYO']

TIMEFRAMES = {
    "15m": {"label": "15 Dakika", "source_interval": "15m", "period": "60d", "weight": 0.10},
    "30m": {"label": "30 Dakika", "source_interval": "15m", "period": "60d", "weight": 0.12},
    "1h":  {"label": "1 Saat", "source_interval": "1h", "period": "120d", "weight": 0.16},
    "4h":  {"label": "4 Saat", "source_interval": "1h", "period": "120d", "weight": 0.20},
    "1d":  {"label": "Günlük", "source_interval": "1d", "period": "2y", "weight": 0.25},
    "1w":  {"label": "Haftalık", "source_interval": "1wk", "period": "5y", "weight": 0.17},
}
TIMEFRAME_ORDER = list(TIMEFRAMES)

DATA_MODES = {
    "TL": "TL",
    "USD": "USD",
    "EUR": "EUR",
    "XAU": "ALTIN (XAU)",
}

REFERENCE_TICKERS = {
    "USD": "USDTRY=X",
    "EUR": "EURTRY=X",
    "XAU_GOLD": "GC=F",
}

STAGES = [
    "HAZIRLIK / SIKIŞMA",
    "YENİ TREND",
    "ERKEN TREND",
    "GÜÇLÜ DEVAM",
    "TEYİTLİ TREND",
    "OLGUN TREND",
]

SOURCE_GROUPS = {
    "15m": {"period": "60d", "interval": "15m"},
    "1h":  {"period": "120d", "interval": "1h"},
    "1d":  {"period": "2y", "interval": "1d"},
    "1wk": {"period": "5y", "interval": "1wk"},
}


@dataclass
class AppConfig:
    data_modes: list[str] = field(default_factory=lambda: ["TL"])
    timeframes: list[str] = field(default_factory=lambda: ["1h", "4h", "1d"])
    stages: list[str] = field(default_factory=lambda: STAGES[:-1])
    early_scan: bool = False

    use_mtf: bool = True
    require_upper_tf_alignment: bool = False
    require_momentum_chain: bool = False
    prioritize_early: bool = True
    hide_high_risk: bool = True
    require_volume_explosion: bool = False
    filter_ema_distance: bool = True
    only_candidates: bool = True

    sort_by: str = "Akıllı Skor"
    show_count: str = "İlk 100"
    max_workers: int = 8
    chunk_size: int = 35

    min_strength: float = 62.0
    min_quality: float = 55.0
    min_confidence: float = 58.0
    max_risk: float = 72.0
    max_ema_distance: float = 1.80
    min_relative_volume: float = 1.50
    min_mtf_alignment: float = 60.0

    only_closed_bars: bool = True

    @classmethod
    def load(cls) -> "AppConfig":
        if not SETTINGS_FILE.exists():
            return cls()
        try:
            raw = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
            valid = {field.name for field in cls.__dataclass_fields__.values()}
            return cls(**{k: v for k, v in raw.items() if k in valid})
        except Exception:
            return cls()

    def save(self) -> None:
        try:
            SETTINGS_FILE.write_text(
                json.dumps(asdict(self), ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
        except Exception:
            pass


def clamp(value: float, low: float, high: float) -> float:
    return max(low, min(high, value))


def safe_float(value: Any, default: float = 0.0) -> float:
    try:
        if pd.isna(value) or np.isinf(value):
            return default
        return float(value)
    except Exception:
        return default


def tanh_score(value: float, scale: float = 1.0) -> float:
    return math.tanh(value / scale) if scale else 0.0


def percentile_rank(series: pd.Series, lookback: int = 120) -> float:
    window = series.tail(lookback).dropna()
    if len(window) < 10:
        return 50.0
    return float((window <= window.iloc[-1]).mean() * 100.0)


def consecutive_true_count(series: pd.Series) -> int:
    count = 0
    for value in reversed(series.fillna(False).astype(bool).tolist()):
        if not value:
            break
        count += 1
    return count


def clean_ohlcv(df: pd.DataFrame | None) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame()
    work = df.copy()
    if isinstance(work.columns, pd.MultiIndex):
        work.columns = [str(c[0]) for c in work.columns]
    work.columns = [str(c).split(".")[0] for c in work.columns]
    required = ["Open", "High", "Low", "Close", "Volume"]
    if not all(col in work.columns for col in required):
        return pd.DataFrame()
    work = work[required].replace([np.inf, -np.inf], np.nan)
    work = work.dropna(subset=["Open", "High", "Low", "Close"])
    work["Volume"] = work["Volume"].fillna(0.0)
    return work.sort_index()


def to_istanbul_index(df: pd.DataFrame) -> pd.DataFrame:
    work = clean_ohlcv(df)
    if work.empty or not isinstance(work.index, pd.DatetimeIndex):
        return work
    idx = pd.DatetimeIndex(work.index)
    try:
        idx = idx.tz_localize(BIST_TZ) if idx.tz is None else idx.tz_convert(BIST_TZ)
    except Exception:
        idx = pd.to_datetime(idx, utc=True).tz_convert(BIST_TZ)
    work.index = idx
    return work[~work.index.duplicated(keep="last")].sort_index()


def resample_session(df: pd.DataFrame, rule: str) -> pd.DataFrame:
    work = to_istanbul_index(df)
    if work.empty:
        return work
    work = work[
        (work.index.dayofweek < 5)
        & (work.index.time >= dt_time(10, 0))
        & (work.index.time <= dt_time(18, 15))
    ]
    parts: list[pd.DataFrame] = []
    for _, day in work.groupby(work.index.normalize()):
        sampled = day.resample(
            rule,
            label="right",
            closed="right",
            origin="start_day",
            offset="10h",
        ).agg({
            "Open": "first",
            "High": "max",
            "Low": "min",
            "Close": "last",
            "Volume": "sum",
        })
        sampled = sampled.dropna(subset=["Open", "High", "Low", "Close"])
        sampled = sampled[
            (sampled.index.time > dt_time(10, 0))
            & (sampled.index.time <= dt_time(18, 30))
        ]
        if not sampled.empty:
            parts.append(sampled)
    return clean_ohlcv(pd.concat(parts).sort_index()) if parts else pd.DataFrame()


def prepare_timeframe(df: pd.DataFrame, timeframe: str) -> pd.DataFrame:
    if timeframe == "15m":
        return resample_session(df, "15min")
    if timeframe == "30m":
        return resample_session(df, "30min")
    if timeframe == "1h":
        return resample_session(df, "1h")
    if timeframe == "4h":
        return resample_session(df, "4h")
    return clean_ohlcv(df)


def align_reference(stock: pd.DataFrame, ref: pd.DataFrame | None) -> pd.DataFrame | None:
    if ref is None or ref.empty:
        return None
    union = stock.index.union(ref.index).sort_values()
    return ref.reindex(union).ffill().bfill().reindex(stock.index)


def convert_mode(
    stock: pd.DataFrame,
    mode: str,
    reference: pd.DataFrame | None,
) -> pd.DataFrame | None:
    if mode == "TL":
        return stock.copy()
    ref = align_reference(stock, reference)
    if ref is None:
        return None
    eps = 1e-12
    result = pd.DataFrame(index=stock.index)
    result["Open"] = stock["Open"] / ref["Open"].clip(lower=eps)
    result["High"] = stock["High"] / ref["Low"].clip(lower=eps)
    result["Low"] = stock["Low"] / ref["High"].clip(lower=eps)
    result["Close"] = stock["Close"] / ref["Close"].clip(lower=eps)
    result["Volume"] = stock["Volume"]
    return clean_ohlcv(result)


class MarketData:
    """Toplu veri indirme, ayrıştırma ve referans önbelleği."""

    def __init__(self, config: AppConfig):
        self.config = config
        self.reference_cache: dict[tuple[str, str], pd.DataFrame | None] = {}

    @staticmethod
    def _chunks(items: list[str], size: int) -> Iterable[list[str]]:
        for start in range(0, len(items), size):
            yield items[start:start + size]

    @staticmethod
    def _extract_symbol(downloaded: pd.DataFrame, ticker: str) -> pd.DataFrame:
        if downloaded is None or downloaded.empty:
            return pd.DataFrame()
        if not isinstance(downloaded.columns, pd.MultiIndex):
            return clean_ohlcv(downloaded)
        level0 = set(map(str, downloaded.columns.get_level_values(0)))
        level1 = set(map(str, downloaded.columns.get_level_values(1)))
        try:
            if ticker in level0:
                return clean_ohlcv(downloaded[ticker])
            if ticker in level1:
                return clean_ohlcv(downloaded.xs(ticker, axis=1, level=1))
        except Exception:
            return pd.DataFrame()
        return pd.DataFrame()

    def download_source_group(
        self,
        symbols: list[str],
        source_interval: str,
        progress: Callable[[str], None] | None = None,
    ) -> dict[str, pd.DataFrame]:
        cfg = SOURCE_GROUPS[source_interval]
        tickers = [f"{symbol}.IS" for symbol in symbols]
        output: dict[str, pd.DataFrame] = {}
        chunks = list(self._chunks(tickers, self.config.chunk_size))

        for index, chunk in enumerate(chunks, start=1):
            if progress:
                progress(
                    f"{source_interval} verisi indiriliyor "
                    f"({index}/{len(chunks)})"
                )
            try:
                data = yf.download(
                    tickers=" ".join(chunk),
                    period=cfg["period"],
                    interval=cfg["interval"],
                    group_by="ticker",
                    auto_adjust=False,
                    threads=True,
                    progress=False,
                    timeout=30,
                )
            except Exception:
                continue

            for ticker in chunk:
                frame = self._extract_symbol(data, ticker)
                if not frame.empty:
                    output[ticker.removesuffix(".IS")] = frame
        return output

    def download_reference(
        self,
        ticker: str,
        source_interval: str,
    ) -> pd.DataFrame | None:
        cfg = SOURCE_GROUPS[source_interval]
        try:
            data = yf.download(
                ticker,
                period=cfg["period"],
                interval=cfg["interval"],
                auto_adjust=False,
                progress=False,
                threads=False,
                timeout=30,
            )
            frame = clean_ohlcv(data)
            return frame if not frame.empty else None
        except Exception:
            return None

    def build_references(
        self,
        selected_timeframes: list[str],
        modes: list[str],
        progress: Callable[[str], None] | None = None,
    ) -> None:
        source_intervals = {
            TIMEFRAMES[tf]["source_interval"] for tf in selected_timeframes
        }
        for source in source_intervals:
            usd = None
            if "USD" in modes or "XAU" in modes:
                if progress:
                    progress(f"USDTRY referansı hazırlanıyor ({source})")
                usd = self.download_reference(REFERENCE_TICKERS["USD"], source)
                self.reference_cache[("USD", source)] = usd

            if "EUR" in modes:
                if progress:
                    progress(f"EURTRY referansı hazırlanıyor ({source})")
                self.reference_cache[("EUR", source)] = self.download_reference(
                    REFERENCE_TICKERS["EUR"], source
                )

            if "XAU" in modes:
                if progress:
                    progress(f"Altın referansı hazırlanıyor ({source})")
                gold = self.download_reference(REFERENCE_TICKERS["XAU_GOLD"], source)
                if usd is None or gold is None:
                    self.reference_cache[("XAU", source)] = None
                else:
                    idx = usd.index.union(gold.index).sort_values()
                    u = usd.reindex(idx).ffill().bfill()
                    g = gold.reindex(idx).ffill().bfill()
                    xau = pd.DataFrame(index=idx)
                    xau["Open"] = u["Open"] * g["Open"]
                    xau["High"] = u["High"] * g["High"]
                    xau["Low"] = u["Low"] * g["Low"]
                    xau["Close"] = u["Close"] * g["Close"]
                    xau["Volume"] = 0.0
                    self.reference_cache[("XAU", source)] = clean_ohlcv(xau)

    def reference_for(self, mode: str, timeframe: str) -> pd.DataFrame | None:
        source = TIMEFRAMES[timeframe]["source_interval"]
        return self.reference_cache.get((mode, source))


class SignalEngine:
    """Tek sembol + tek periyot + tek veri modu için skor motoru."""

    @staticmethod
    def ema(series: pd.Series, length: int) -> pd.Series:
        return series.ewm(span=length, adjust=False).mean()

    @staticmethod
    def rma(series: pd.Series, length: int) -> pd.Series:
        return series.ewm(alpha=1 / length, adjust=False, min_periods=length).mean()

    def atr(self, df: pd.DataFrame, length: int = 14) -> pd.Series:
        prev = df["Close"].shift(1)
        tr = pd.concat([
            df["High"] - df["Low"],
            (df["High"] - prev).abs(),
            (df["Low"] - prev).abs(),
        ], axis=1).max(axis=1)
        return self.rma(tr, length)

    def rsi(self, series: pd.Series, length: int = 14) -> pd.Series:
        delta = series.diff()
        up = delta.clip(lower=0)
        down = -delta.clip(upper=0)
        avg_up = self.rma(up, length)
        avg_down = self.rma(down, length)
        rs = avg_up / avg_down.replace(0, np.nan)
        return (100 - 100 / (1 + rs)).fillna(50)

    def adx(self, df: pd.DataFrame, length: int = 14):
        up_move = df["High"].diff()
        down_move = -df["Low"].diff()
        plus_dm = pd.Series(
            np.where((up_move > down_move) & (up_move > 0), up_move, 0.0),
            index=df.index,
        )
        minus_dm = pd.Series(
            np.where((down_move > up_move) & (down_move > 0), down_move, 0.0),
            index=df.index,
        )
        atr_value = self.atr(df, length)
        plus_di = 100 * self.rma(plus_dm, length) / atr_value.replace(0, np.nan)
        minus_di = 100 * self.rma(minus_dm, length) / atr_value.replace(0, np.nan)
        dx = 100 * (plus_di - minus_di).abs() / (plus_di + minus_di).replace(0, np.nan)
        return self.rma(dx, length).fillna(0), plus_di.fillna(0), minus_di.fillna(0)

    @staticmethod
    def efficiency_ratio(close: pd.Series, length: int = 20) -> pd.Series:
        net = close - close.shift(length)
        path = close.diff().abs().rolling(length).sum()
        return (net / path.replace(0, np.nan)).fillna(0)

    @staticmethod
    def cmf(df: pd.DataFrame, length: int = 20) -> pd.Series:
        spread = (df["High"] - df["Low"]).replace(0, np.nan)
        mult = ((2 * df["Close"] - df["High"] - df["Low"]) / spread).fillna(0)
        mfv = mult * df["Volume"]
        return (
            mfv.rolling(length).sum()
            / df["Volume"].rolling(length).sum().replace(0, np.nan)
        ).fillna(0)

    @staticmethod
    def obv(df: pd.DataFrame) -> pd.Series:
        direction = np.sign(df["Close"].diff()).fillna(0)
        return (direction * df["Volume"]).cumsum()

    def calculate(self, df: pd.DataFrame) -> dict[str, Any] | None:
        if df is None or len(df) < 160:
            return None

        close, high, low = df["Close"], df["High"], df["Low"]
        open_, volume = df["Open"], df["Volume"]

        atr_s = self.atr(df)
        atr_now = max(safe_float(atr_s.iloc[-1], close.iloc[-1] * 0.01), 1e-9)
        atr_pct_s = atr_s / close.replace(0, np.nan) * 100
        atr_pct = safe_float(atr_pct_s.iloc[-1])

        ema20 = self.ema(close, 20)
        ema50 = self.ema(close, 50)
        ema200 = self.ema(close, 200)
        rsi_s = self.rsi(close)
        roc = close.pct_change(10) * 100

        macd = self.ema(close, 12) - self.ema(close, 26)
        hist = macd - self.ema(macd, 9)

        adx_s, plus_di, minus_di = self.adx(df)
        er_s = self.efficiency_ratio(close)
        cmf_s = self.cmf(df)
        obv_s = self.obv(df)

        vol_avg = volume.rolling(20).mean()
        rel_vol_s = volume / vol_avg.replace(0, np.nan)
        rel_vol = safe_float(rel_vol_s.iloc[-1], 1.0)

        value = close * volume
        rel_value = value / value.rolling(20).mean().replace(0, np.nan)

        candle_range = (high - low).replace(0, np.nan)
        pressure = ((2 * close - high - low) / candle_range).fillna(0)

        volume_raw = (
            0.45 * tanh_score(rel_vol - 1.0, 0.75) * safe_float(pressure.iloc[-1])
            + 0.30 * tanh_score(
                safe_float(rel_vol_s.iloc[-1] - rel_vol_s.iloc[-4]), 0.75
            ) * np.sign(close.iloc[-1] - close.iloc[-4])
            + 0.25 * tanh_score(safe_float(cmf_s.iloc[-1]), 0.20)
        )
        volume_score = clamp(50 + volume_raw * 50, 0, 100)

        ret_atr = (close.iloc[-1] - close.iloc[-6]) / atr_now
        ema_dist_signed = (close.iloc[-1] - ema20.iloc[-1]) / atr_now
        ema_slope = (ema20.iloc[-1] - ema20.iloc[-6]) / atr_now
        structure = (
            1.0 if close.iloc[-1] >= high.iloc[-21:-1].max()
            else -1.0 if close.iloc[-1] <= low.iloc[-21:-1].min()
            else 0.0
        )
        stack = (
            1.0 if close.iloc[-1] > ema20.iloc[-1] > ema50.iloc[-1] > ema200.iloc[-1]
            else -1.0 if close.iloc[-1] < ema20.iloc[-1] < ema50.iloc[-1] < ema200.iloc[-1]
            else 0.0
        )
        price_raw = (
            0.35 * tanh_score(ret_atr, 2.0)
            + 0.25 * tanh_score(ema_dist_signed, 2.0)
            + 0.20 * tanh_score(ema_slope, 1.0)
            + 0.10 * structure
            + 0.10 * stack
        )
        price_score = clamp(50 + price_raw * 50, 0, 100)

        volatility_floor = max(atr_pct, 0.25)
        roc_norm = safe_float(roc.iloc[-1]) / volatility_floor
        rsi_now = safe_float(rsi_s.iloc[-1], 50)
        rsi_center = (rsi_now - 50) / 25
        rsi_accel = (rsi_now - safe_float(rsi_s.iloc[-4], 50)) / 10
        hist_scale = max(safe_float(hist.tail(60).std()), close.iloc[-1] * 0.0001)
        hist_norm = safe_float(hist.iloc[-1]) / hist_scale
        hist_accel = safe_float(hist.iloc[-1] - hist.iloc[-3]) / hist_scale
        momentum_raw = (
            0.35 * tanh_score(roc_norm, 2.0)
            + 0.20 * tanh_score(rsi_center)
            + 0.15 * tanh_score(rsi_accel)
            + 0.15 * tanh_score(hist_norm, 2.0)
            + 0.15 * tanh_score(hist_accel, 1.5)
        )
        momentum_score = clamp(50 + momentum_raw * 50, 0, 100)

        bb_mid = close.rolling(20).mean()
        bb_width = 4 * close.rolling(20).std() / bb_mid.replace(0, np.nan) * 100
        atr_rank = percentile_rank(atr_pct_s)
        bbw_rank = percentile_rank(bb_width)
        volatility_confidence = clamp(100 - abs(atr_rank - 55) * 1.35, 25, 100)
        risk = clamp(0.60 * atr_rank + 0.40 * bbw_rank, 0, 100)

        er_now = safe_float(er_s.iloc[-1])
        adx_now = safe_float(adx_s.iloc[-1])
        body = abs(close.iloc[-1] - open_.iloc[-1])
        upper = high.iloc[-1] - max(close.iloc[-1], open_.iloc[-1])
        lower = min(close.iloc[-1], open_.iloc[-1]) - low.iloc[-1]
        wick_penalty = clamp(
            max(upper, lower) / max(body, atr_now * 0.05), 0, 5
        ) / 5
        quality = clamp(
            (
                0.45 * abs(er_now)
                + 0.35 * clamp(adx_now / 50, 0, 1)
                + 0.20 * (1 - wick_penalty)
            ) * 100,
            0,
            100,
        )

        obv_slope = safe_float(obv_s.iloc[-1] - obv_s.iloc[-6])
        obv_scale = max(safe_float(obv_s.diff().abs().tail(60).mean()) * 5, 1.0)
        participation_raw = (
            0.35 * tanh_score(obv_slope / obv_scale)
            + 0.35 * tanh_score(safe_float(cmf_s.iloc[-1]), 0.20)
            + 0.30 * tanh_score(safe_float(rel_value.iloc[-1], 1.0) - 1.0, 0.75)
              * np.sign(close.iloc[-1] - close.iloc[-3])
        )
        participation = clamp(50 + participation_raw * 50, 0, 100)

        squeeze = bbw_rank <= 25
        explosion = bbw_rank >= 70 and atr_rank >= 65
        if squeeze:
            regime, regime_score = "SIKIŞMA", 55.0
        elif explosion:
            regime, regime_score = "VOLATİL PATLAMA", 60.0
        elif adx_now >= 25 and abs(er_now) >= 0.25:
            regime = "YÜKSELİŞ TRENDİ" if er_now > 0 else "DÜŞÜŞ TRENDİ"
            regime_score = 80.0
        else:
            regime, regime_score = "YATAY / GEÇİŞ", 45.0

        directional = (
            0.30 * ((price_score - 50) / 50)
            + 0.20 * ((momentum_score - 50) / 50)
            + 0.15 * ((volume_score - 50) / 50)
            + 0.10 * ((participation - 50) / 50)
        )
        multiplier = (
            0.55
            + 0.20 * quality / 100
            + 0.15 * volatility_confidence / 100
            + 0.10 * regime_score / 100
        )
        signed = clamp(directional * multiplier, -1, 1)
        long_strength = clamp(50 + signed * 50, 0, 100)
        short_strength = 100 - long_strength
        direction = "AL" if long_strength >= 50 else "SAT"
        strength = long_strength if direction == "AL" else short_strength

        signs = np.sign([
            price_score - 50,
            momentum_score - 50,
            volume_score - 50,
            participation - 50,
        ])
        agreement = max(np.sum(signs > 0), np.sum(signs < 0)) / 4 * 100
        confidence = clamp(
            0.45 * agreement
            + 0.30 * quality
            + 0.15 * volatility_confidence
            + 0.10 * clamp(abs(er_now) * 100 + adx_now, 0, 100),
            0,
            100,
        )

        bull_series = (close > ema20) & (ema20 > ema50)
        bear_series = (close < ema20) & (ema20 < ema50)
        trend_age = consecutive_true_count(
            bull_series if direction == "AL" else bear_series
        )
        ema_distance = abs(close.iloc[-1] - ema20.iloc[-1]) / atr_now

        previous_momentum = clamp(
            50
            + (
                0.35 * tanh_score(safe_float(roc.iloc[-2]) / volatility_floor, 2)
                + 0.20 * tanh_score(
                    (safe_float(rsi_s.iloc[-2], 50) - 50) / 25
                )
            ) * 50,
            0,
            100,
        )
        momentum_change = momentum_score - previous_momentum

        if trend_age <= 5:
            age_score, age_label = 94.0, "YENİ"
        elif trend_age <= 12:
            age_score, age_label = 82.0, "ERKEN"
        elif trend_age <= 30:
            age_score, age_label = 52.0, "OLGUN"
        else:
            age_score, age_label = 28.0, "YAŞLI"

        proximity = clamp(100 - ema_distance * 28, 0, 100)
        acceleration = clamp(50 + momentum_change * 2.5, 0, 100)
        overstretch_rsi = (
            max(rsi_now - 68, 0) / 22
            if direction == "AL"
            else max(32 - rsi_now, 0) / 22
        )
        earlyness = clamp(
            0.50 * age_score
            + 0.30 * proximity
            + 0.20 * acceleration
            - overstretch_rsi * 22,
            0,
            100,
        )

        warning = (
            (direction == "AL" and strength >= 65 and momentum_score < 50 and participation < 50)
            or (direction == "SAT" and strength >= 65 and momentum_score > 50 and participation > 50)
            or (trend_age >= 12 and strength >= 68 and momentum_change < -5 and participation < 48)
        )
        overextended = (
            ema_distance >= 2.5
            or overstretch_rsi >= 0.55
            or (trend_age >= 30 and ema_distance >= 1.8)
        )

        if warning and trend_age >= 10:
            stage = "TREND YORULUYOR"
        elif overextended:
            stage = "UZAMIŞ / GEÇ"
        elif squeeze and strength >= 55 and trend_age <= 3:
            stage = "HAZIRLIK / SIKIŞMA"
        elif strength >= 62 and trend_age <= 5 and momentum_change > -2:
            stage = "YENİ TREND"
        elif strength >= 64 and trend_age <= 12 and momentum_change > -4:
            stage = "ERKEN TREND"
        elif strength >= 70 and trend_age <= 22 and quality >= 58:
            stage = "GÜÇLÜ DEVAM"
        elif strength >= 62 and trend_age <= 30:
            stage = "TEYİTLİ TREND"
        elif strength >= 60 and trend_age > 30:
            stage = "OLGUN TREND"
        else:
            stage = "NÖTR / BEKLE"

        entry_score = clamp(
            0.35 * strength + 0.30 * earlyness
            + 0.20 * confidence + 0.15 * quality
            - max(risk - 65, 0) * 0.25,
            0,
            100,
        )
        opportunity = clamp(
            0.35 * strength + 0.30 * earlyness
            + 0.20 * confidence + 0.15 * quality
            - max(risk - 60, 0) * 0.20
            - (18 if stage == "UZAMIŞ / GEÇ" else 0)
            - (15 if stage == "TREND YORULUYOR" else 0)
            - (8 if stage == "OLGUN TREND" else 0),
            0,
            100,
        )

        action = (
            "ALIM ADAYI"
            if stage in ("YENİ TREND", "ERKEN TREND") and opportunity >= 65
            else "GERİ ÇEKİLME BEKLE"
            if stage in ("GÜÇLÜ DEVAM", "TEYİTLİ TREND")
            else "TAKİP ET"
            if stage == "HAZIRLIK / SIKIŞMA"
            else "YENİ ALIM YAPMA"
            if stage in ("OLGUN TREND", "UZAMIŞ / GEÇ", "TREND YORULUYOR")
            else "BEKLE"
        )

        candidate = (
            strength >= 62 and quality >= 55 and confidence >= 58
            and risk <= 72 and opportunity >= 60 and earlyness >= 45
            and stage in STAGES
        )

        return {
            "direction": direction,
            "strength": round(strength, 2),
            "long_strength": round(long_strength, 2),
            "short_strength": round(short_strength, 2),
            "entry_score": round(entry_score, 2),
            "opportunity_score": round(opportunity, 2),
            "earlyness_score": round(earlyness, 2),
            "trend_age": trend_age,
            "trend_age_label": age_label,
            "entry_action": action,
            "ema_distance_atr": round(ema_distance, 2),
            "momentum_change": round(momentum_change, 2),
            "confidence": round(confidence, 2),
            "quality": round(quality, 2),
            "risk": round(risk, 2),
            "volume_score": round(volume_score, 2),
            "price_score": round(price_score, 2),
            "momentum_score": round(momentum_score, 2),
            "volatility_confidence": round(volatility_confidence, 2),
            "participation_score": round(participation, 2),
            "relative_volume": round(rel_vol, 2),
            "atr_pct": round(atr_pct, 2),
            "adx": round(adx_now, 2),
            "rsi": round(rsi_now, 2),
            "cmf": round(safe_float(cmf_s.iloc[-1]), 3),
            "er": round(er_now, 3),
            "regime": regime,
            "stage": stage,
            "candidate": candidate,
            "early_warning": warning,
            "close": round(safe_float(close.iloc[-1]), 4),
            "timestamp": str(df.index[-1]),
        }


class MTFAggregator:
    """Sembol + veri modu başına tek satırlık çoklu zaman dilimi özeti."""

    @staticmethod
    def summarize(results: list[dict[str, Any]]) -> list[dict[str, Any]]:
        grouped: dict[tuple[str, str], list[dict[str, Any]]] = {}
        for item in results:
            grouped.setdefault((item["symbol"], item["data_mode"]), []).append(item)

        rows: list[dict[str, Any]] = []
        for (symbol, mode), group in grouped.items():
            by_tf = {item["timeframe"]: item for item in group}
            available = [tf for tf in TIMEFRAME_ORDER if tf in by_tf]
            if not available:
                continue

            total_weight = sum(TIMEFRAMES[tf]["weight"] for tf in available)
            weights = {
                tf: TIMEFRAMES[tf]["weight"] / total_weight for tf in available
            }

            def weighted(field: str) -> float:
                return sum(by_tf[tf][field] * weights[tf] for tf in available)

            al_count = sum(by_tf[tf]["direction"] == "AL" for tf in available)
            sat_count = len(available) - al_count
            dominant = "AL" if al_count >= sat_count else "SAT"
            aligned_count = al_count if dominant == "AL" else sat_count
            alignment = aligned_count / len(available) * 100

            signed = sum(
                (1 if by_tf[tf]["direction"] == "AL" else -1)
                * ((by_tf[tf]["strength"] - 50) / 50)
                * weights[tf]
                for tf in available
            )

            lower_tfs = [tf for tf in ("15m", "30m", "1h") if tf in by_tf]
            upper_tfs = [tf for tf in ("4h", "1d", "1w") if tf in by_tf]
            lower_direction = dominant
            if lower_tfs:
                lower_al = sum(by_tf[tf]["direction"] == "AL" for tf in lower_tfs)
                lower_direction = "AL" if lower_al >= len(lower_tfs) / 2 else "SAT"
            upper_direction = by_tf[upper_tfs[-1]]["direction"] if upper_tfs else None
            upper_aligned = upper_direction is None or lower_direction == upper_direction

            ordered_momentum = [
                by_tf[tf]["momentum_score"] for tf in available
            ]
            if len(ordered_momentum) >= 2:
                short_mean = float(np.mean(ordered_momentum[:2]))
                long_mean = float(np.mean(ordered_momentum[-2:]))
                momentum_delta = short_mean - long_mean
            else:
                momentum_delta = 0.0

            if dominant == "AL":
                if momentum_delta >= 8:
                    chain, chain_bonus = "ALT TF HIZLANIYOR", 8
                elif momentum_delta <= -10:
                    chain, chain_bonus = "ALT TF ZAYIFLIYOR", -8
                else:
                    chain, chain_bonus = "DENGELİ", 0
            else:
                if momentum_delta <= -8:
                    chain, chain_bonus = "ALT TF SAT HIZLANIYOR", 8
                elif momentum_delta >= 10:
                    chain, chain_bonus = "ALT TF SAT ZAYIFLIYOR", -8
                else:
                    chain, chain_bonus = "DENGELİ", 0

            opportunity = weighted("opportunity_score")
            earlyness = weighted("earlyness_score")
            confidence = weighted("confidence")
            quality = weighted("quality")
            risk = weighted("risk")
            rel_volume = weighted("relative_volume")
            ema_distance = weighted("ema_distance_atr")
            candidate_count = sum(by_tf[tf]["candidate"] for tf in available)
            early_count = sum(
                by_tf[tf]["stage"] in (
                    "HAZIRLIK / SIKIŞMA", "YENİ TREND", "ERKEN TREND"
                )
                for tf in available
            )
            warnings = sum(by_tf[tf]["early_warning"] for tf in available)

            mtf_score = clamp(
                0.45 * alignment
                + 0.35 * opportunity
                + 0.20 * confidence
                + chain_bonus
                + (5 if upper_aligned else -12),
                0,
                100,
            )
            continuity = clamp(
                candidate_count / len(available) * 70
                + early_count / len(available) * 30,
                0,
                100,
            )
            smart = clamp(
                0.30 * opportunity
                + 0.20 * earlyness
                + 0.18 * mtf_score
                + 0.12 * confidence
                + 0.10 * quality
                + 0.10 * continuity
                - max(risk - 65, 0) * 0.25
                - warnings * 2,
                0,
                100,
            )

            best = max(
                group,
                key=lambda row: (
                    row["opportunity_score"],
                    row["earlyness_score"],
                    row["confidence"],
                ),
            )

            if smart >= 82 and alignment >= 70 and earlyness >= 62:
                decision, grade = (
                    ("GÜÇLÜ AL", "A+") if dominant == "AL"
                    else ("GÜÇLÜ SAT", "A+")
                )
            elif smart >= 74 and alignment >= 60:
                decision, grade = (dominant, "A")
            elif smart >= 65:
                decision, grade = ("TAKİP", "B+")
            elif smart >= 55:
                decision, grade = ("BEKLE", "B")
            else:
                decision, grade = ("UZAK DUR", "C")
            if risk >= 78 or warnings >= max(2, len(available) // 2):
                decision, grade = "RİSKLİ / BEKLE", "C"

            row: dict[str, Any] = {
                "symbol": symbol,
                "data_mode": mode,
                "data_mode_label": DATA_MODES[mode],
                "decision": decision,
                "grade": grade,
                "smart_score": round(smart, 2),
                "dominant_direction": dominant,
                "lower_direction": lower_direction,
                "upper_direction": upper_direction or "—",
                "upper_tf_aligned": upper_aligned,
                "mtf_score": round(mtf_score, 2),
                "mtf_alignment": round(alignment, 2),
                "opportunity": round(opportunity, 2),
                "earlyness": round(earlyness, 2),
                "confidence": round(confidence, 2),
                "quality": round(quality, 2),
                "risk": round(risk, 2),
                "relative_volume": round(rel_volume, 2),
                "ema_distance_atr": round(ema_distance, 2),
                "continuity": round(continuity, 2),
                "candidate_periods": candidate_count,
                "scanned_periods": len(available),
                "momentum_chain": chain,
                "momentum_delta": round(momentum_delta, 2),
                "best_timeframe": best["timeframe_label"],
                "best_stage": best["stage"],
                "best_action": best["entry_action"],
                "best_trend_age": best["trend_age"],
                "warning_count": warnings,
                "stages": sorted({item["stage"] for item in group}),
            }
            for tf in TIMEFRAME_ORDER:
                label = TIMEFRAMES[tf]["label"]
                item = by_tf.get(tf)
                row[f"{label} Durum"] = (
                    f'{item["direction"]} · {item["stage"]}' if item else "—"
                )
                row[f"{label} Fırsat"] = (
                    item["opportunity_score"] if item else np.nan
                )
                row[f"{label} Momentum"] = (
                    item["momentum_score"] if item else np.nan
                )
            rows.append(row)

        return sorted(
            rows,
            key=lambda row: (
                row["smart_score"],
                row["mtf_score"],
                row["earlyness"],
            ),
            reverse=True,
        )


class ScannerService:
    """Toplu taramayı veri grupları üzerinden yürütür."""

    def __init__(self, config: AppConfig):
        self.config = config
        self.data = MarketData(config)
        self.engine = SignalEngine()

    def scan(
        self,
        symbols: list[str],
        progress: Callable[[dict[str, Any]], None],
        stop_event: threading.Event,
        pause_event: threading.Event,
    ) -> list[dict[str, Any]]:
        selected_tf = list(self.config.timeframes)
        modes = list(self.config.data_modes)

        def wait_if_paused() -> bool:
            while pause_event.is_set() and not stop_event.is_set():
                time.sleep(0.15)
            return stop_event.is_set()

        stage_counts: dict[str, int] = {}
        results: list[dict[str, Any]] = []
        total_symbols = len(symbols)

        def emit(percent: float, phase: str, message: str, processed: int = 0):
            progress({
                "percent": percent,
                "phase": phase,
                "message": message,
                "processed": processed,
                "total": total_symbols,
                "candidates": sum(1 for row in results if row["candidate"]),
                "stage_counts": dict(stage_counts),
            })

        emit(0.0, "Hazırlanıyor", "Kur ve altın referansları hazırlanıyor...")
        self.data.build_references(
            selected_tf,
            modes,
            lambda msg: emit(1.0, "Referans veri", msg),
        )
        if stop_event.is_set():
            return []

        source_to_tfs: dict[str, list[str]] = {}
        for tf in selected_tf:
            source_to_tfs.setdefault(TIMEFRAMES[tf]["source_interval"], []).append(tf)

        total_units = max(total_symbols * len(source_to_tfs), 1)
        completed_units = 0
        processed_symbols = 0

        for source, timeframes in source_to_tfs.items():
            if wait_if_paused():
                break

            emit(completed_units / total_units * 100, "Veri indiriliyor", f"{source} verisi indiriliyor...", processed_symbols)
            raw_by_symbol = self.data.download_source_group(
                symbols,
                source,
                lambda msg: emit(completed_units / total_units * 100, "Veri indiriliyor", msg, processed_symbols),
            )

            for symbol_index, symbol in enumerate(symbols, start=1):
                if wait_if_paused():
                    break

                raw = raw_by_symbol.get(symbol)
                if raw is not None and not raw.empty:
                    for tf in timeframes:
                        if wait_if_paused():
                            break
                        prepared = prepare_timeframe(raw, tf)
                        if len(prepared) < 160:
                            continue
                        for mode in modes:
                            if wait_if_paused():
                                break
                            ref = None if mode == "TL" else self.data.reference_for(mode, tf)
                            converted = convert_mode(prepared, mode, ref)
                            if converted is None or len(converted) < 160:
                                continue
                            score = self.engine.calculate(converted)
                            if score is None:
                                continue
                            score.update({
                                "symbol": symbol,
                                "data_mode": mode,
                                "data_mode_label": DATA_MODES[mode],
                                "timeframe": tf,
                                "timeframe_label": TIMEFRAMES[tf]["label"],
                            })
                            results.append(score)
                            stage_counts[score["stage"]] = stage_counts.get(score["stage"], 0) + 1

                processed_symbols = max(processed_symbols, symbol_index)
                completed_units += 1
                emit(
                    min(completed_units / total_units * 100, 99.5),
                    "Skor hesaplanıyor",
                    f"{symbol} analiz edildi · {source}",
                    processed_symbols,
                )

            if stop_event.is_set():
                break

        emit(
            100.0 if not stop_event.is_set() else min(completed_units / total_units * 100, 99.0),
            "Durduruldu" if stop_event.is_set() else "Tamamlandı",
            "Tarama kullanıcı tarafından durduruldu." if stop_event.is_set() else f"Tarama tamamlandı: {len(results)} sonuç",
            processed_symbols,
        )
        return sorted(
            results,
            key=lambda row: (
                row["candidate"],
                row["opportunity_score"],
                row["earlyness_score"],
                row["confidence"],
            ),
            reverse=True,
        )
