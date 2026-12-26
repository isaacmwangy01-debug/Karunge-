#!/usr/bin/env python3
"""
main.py — Quant Master & Sports Jackpot v5.8 (Full Integrated, Live-Internet & APK-Ready Edition)
=================================================================================================
Integrates 100% of existing engines + upgraded v5.3-v5.8 modules:
  1. quant_master_merged_v4 (SelfLearningEngine, Elo, RecencyForm, XGModelDixonColes,
     AutoXGProvider [Understat, FBref, ESPN, OpenFootball, History, Odds-Implied],
     AutoFormProvider, Positional Injuries, AutoPicker, export_jackpot_v4_html,
     SectorRiskEngine, WalkForwardValidator, UnifiedQuantModel)
  2. quant_calibration_unified v5.1 (DATASET_V472, FIXTURES_PRO13, backtest_jackpot,
     UnifiedCalibrationEngine, Triple-Lock, Flashscore & FBref helpers, verify_v51)
  3. multimodal_learning_engine v2.1 + v1.0 compat (Reader, Analyser, Learner,
     MultimodalLearningEngine, MultimodalEngine)
  4. Tier1Engine & Decision (Deterministic NSE & Jackpot decision engine with
     normalized probability simplex, multi-format injury parser, freeze governance)
  5. Upgraded v5.3 - v5.8 Modules:
     - Resilient SSL/TLS & certifi support (_ssl_context, _urlopen_resilient)
     - NSEPriceProvider (Live Yahoo Finance chart quotes for NSE .NR & US tickers with caching)
     - CircuitBreaker (15% max loss protection, cooldown, warn zone, reset, state persistence)
     - BankrollManager (2% per-ticket cap, 5% weekend cap, 3-loss streak halt, persistent state)
     - BubbleDetector & BubbleAutoUpdater (5 macro/NSE/CBK bubble signals -> GREEN/YELLOW/RED
       auto-tightening of CircuitBreaker & BankrollManager + background 18:00 EAT scheduler)
     - FairValueCalculator & FairValueTab (DCF 50% + P/E 30% + Dividend 20% weighted valuation,
       15% margin-of-safety Buy Zone, Sell Zone, auto-feeds QuantReasoner & CircuitBreaker)
     - QuantReasoner (Chain-of-Thought + Test-Time Compute multi-path self-consistency voting
       for both Mega Jackpot matches and NSE stocks, integrated with BubbleDetector & Understat)
     - Tier1_ALL_PLUS_UNDERSTAT voting & LOCKED_MEGA_17 integration
     - Live Internet toggle API (/api/network/toggle) & upgraded v5.8 Mobile/Web UI
  6. APK & Mobile Runtime Wiring:
     - Clean Android/Kivy/WebView/Termux storage discovery (ANDROID_ARGUMENT, ANDROID_PRIVATE,
       ANDROID_APP_PATH, APP_DATA_DIR, and fallback paths)
     - Safe runtime initialization without side-effect network calls at import time
     - Thread-safe locks on persistent state managers & server singletons
     - Automatic fallback port selection if a port is busy + optional Kivy/WebView or browser launch
"""

import argparse
import base64
from concurrent.futures import ThreadPoolExecutor
import csv
from dataclasses import asdict, dataclass
from datetime import date, datetime, timedelta, timezone
import hashlib
import http.server
import io
import json
import math
import os
import random
import re
import socket
import socketserver
import ssl
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
import webbrowser

try:
    import certifi
except ImportError:
    certifi = None

try:
    from PIL import Image
except ImportError:
    Image = None
try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None
try:
    import docx  # python-docx
except ImportError:
    docx = None
try:
    import openpyxl
except ImportError:
    openpyxl = None
try:
    import pandas as pd
except ImportError:
    pd = None
try:
    import cv2
except ImportError:
    cv2 = None
try:
    import pytesseract
except ImportError:
    pytesseract = None

__VERSION__ = "5.8.0-apk"


def _ssl_context():
    """Create a verified SSL context using certifi when available."""
    if certifi is not None:
        try:
            return ssl.create_default_context(cafile=certifi.where())
        except Exception:
            pass
    try:
        return ssl.create_default_context()
    except Exception:
        return None


def _urlopen_resilient(url, timeout=8, headers=None):
    """Open a URL with Android-friendly headers and fallback if device CA store is missing."""
    req = urllib.request.Request(
        url,
        headers=headers
        or {
            "User-Agent": "Mozilla/5.0 (Linux; Android 14) AppleWebKit/537.36 Chrome/126.0 Mobile Safari/537.36",
            "Accept": "application/json,text/html,*/*;q=0.8",
        },
    )
    ctx = _ssl_context()
    try:
        return urllib.request.urlopen(req, timeout=timeout, context=ctx)
    except Exception as exc:
        # Only a certificate-verification failure may fall back to an unverified connection, and only when
        # the user explicitly opted in (QM_ALLOW_INSECURE_SSL=1). The old code retried *every* failure
        # (timeouts, DNS errors...) without verification, which doubled wait times and allowed MITM price feeds.
        reason = getattr(exc, "reason", exc)
        cert_problem = isinstance(reason, ssl.SSLCertVerificationError) or isinstance(exc, ssl.SSLCertVerificationError)
        if cert_problem and os.environ.get("QM_ALLOW_INSECURE_SSL", "") == "1":
            insecure_ctx = ssl._create_unverified_context()
            return urllib.request.urlopen(req, timeout=timeout, context=insecure_ctx)
        raise


def _is_android_runtime():
    """Detect whether execution is occurring inside an Android/APK environment."""
    if os.environ.get("ANDROID_ARGUMENT") or os.environ.get("ANDROID_PRIVATE") or os.environ.get("ANDROID_APP_PATH"):
        return True
    if os.environ.get("ANDROID_ROOT") and os.environ.get("ANDROID_DATA"):
        return True
    if os.path.exists("/system/build.prop"):
        return True
    return False


def get_app_data_dir():
    """Return a writable directory on Android APK, Termux, or Desktop."""
    candidates = [
        os.environ.get("APP_DATA_DIR"),
        os.environ.get("ANDROID_PRIVATE"),
        os.environ.get("ANDROID_ARGUMENT"),
    ]
    for cand in candidates:
        if cand:
            target = cand if cand.endswith("quant_master_v5") else os.path.join(cand, "quant_master_v5")
            try:
                os.makedirs(target, exist_ok=True)
                test_file = os.path.join(target, ".write_test")
                with open(test_file, "w", encoding="utf-8") as tf:
                    tf.write("ok")
                os.remove(test_file)
                return target
            except Exception:
                continue

    home_base = os.path.join(os.path.expanduser("~"), ".quant_master_v5")
    for fallback in (home_base, os.path.join(tempfile.gettempdir(), "quant_master_v5"), "."):
        try:
            os.makedirs(fallback, exist_ok=True)
            test_file = os.path.join(fallback, ".write_test")
            with open(test_file, "w", encoding="utf-8") as tf:
                tf.write("ok")
            os.remove(test_file)
            return fallback
        except Exception:
            continue
    return "."


DATA_DIR = get_app_data_dir()


def app_path(filename):
    """Resolve relative filenames cleanly inside DATA_DIR while preserving existing absolute paths."""
    if not filename:
        return filename
    s = str(filename)
    if os.path.isabs(s):
        return s
    return os.path.join(DATA_DIR, s)


# ================= FROZEN CONFIG =================
MIN_PROB = 0.57
RISK_OFF_MIN_PROB = 0.65
TIER1_RISK_OFF_MIN_PROB = 0.62
MAX_KELLY = 0.08
FREEZE_UNTIL = "2027-11-12"
MIN_TRADE_KES = 25000
T_BILL_DAILY_PCT = 10.0 / 365.0
MIN_EV_TO_COST_MULT = 3.5
MAX_CONCURRENT_TRADES = 3
MAX_PER_SECTOR = 1

FOREIGN = ["SCOM.NR", "EQTY.NR", "KCB.NR", "COOP.NR", "EABL.NR"]
LOCAL = ["DTB.NR", "KPLC.NR", "SASN.NR", "BAT.NR", "NCBA.NR"]
QUOTED = ["SCOM.NR", "EQTY.NR", "KCB.NR", "COOP.NR"]
ORDER_DRIVEN = ["DTB.NR", "KPLC.NR", "SASN.NR", "BAT.NR"]

DEFAULT_SECTORS = {
    "SCOM.NR": "Telecom", "EQTY.NR": "Banking", "KCB.NR": "Banking",
    "COOP.NR": "Banking", "DTB.NR": "Banking", "NCBA.NR": "Banking",
    "EABL.NR": "Consumer", "BAT.NR": "Consumer",
    "KPLC.NR": "Energy", "SASN.NR": "Agriculture", "NVDA": "US_Tech",
}

SUN = {
    "nasi": 239.72, "nasi_day": -0.78, "nasi_wow": 0.66,
    "nse20": 4187.52, "nse20_day": 0.47, "nse20_wow": 2.18,
    "nse10": 2626.29, "nse10_day": -0.77,
    "nse25": 6733.75, "nse25_day": -0.42,
    "banking": 279.79, "banking_day": -0.07,
    "mkt_cap_trn": 4.02, "mkt_cap_day": -0.78,
    "turnover_m": 454.0, "turnover_vs_avg": -0.27,
    "breadth_up": 29, "breadth_down": 21, "breadth_flat": 10,
    "scom": 34.40, "scom_day": -2.27, "scom_vol": 3773465, "scom_value_m": 129.8, "scom_dom": 0.286,
    "eqty": 99.00, "eqty_day": -0.50, "eqty_vol": 583800, "eqty_value_m": 57.8,
    "kcb": 89.50, "kcb_day": -0.28, "kcb_vol": 829100, "kcb_value_m": 74.2,
    "cbr": 8.75, "tbill_91": 8.750, "tbill_182": 8.845, "tbill_364": 9.028,
    "tbill_demand": 2.418, "bond_demand": 1.989,
    "usd_kes": 129.96, "fx_res_bn": 14.699, "import_cover": 5.9,
    "eurobond_wow_bps": -25.87, "kesonia": 8.75, "excess_bn": 31.9,
    "safaricom_h1": 35.9, "ncba_block_bn": 107.3,
    "calib": 0.06,  # Positive = subtractive overconfidence offset
}

MEGA_17 = []
LOCKED_MEGA_17 = ["2", "X", "X", "X", "2", "2", "1", "2", "2", "1", "X", "1", "1", "X", "2", "1", "2"]
LOCKED_MEGA_17_TEXT = ",".join(LOCKED_MEGA_17)
FORM_DATA = {}
FOTMOB_SOFASCORE_LOCK = True

LEAGUE_DRAW_FLOOR = {
    "ENG": 0.27, "EPL": 0.27, "Premier League": 0.27, "Championship": 0.28, "ENG2": 0.28,
    "ESP": 0.28, "La Liga": 0.28, "LaLiga": 0.28,
    "FRA": 0.29, "Ligue 1": 0.29, "Ligue1": 0.29,
    "NED": 0.27, "Eredivisie": 0.27,
    "SWE": 0.28, "Allsvenskan": 0.28,
    "DEN": 0.28, "Superliga": 0.28,
    "ITA": 0.30, "Serie A": 0.29, "SerieA": 0.29, "Serie B": 0.30, "ITA3": 0.30,
    "CZE": 0.28, "GRE": 0.28, "Super League": 0.28,
    "GER": 0.27, "Bundesliga": 0.27,
    "NOR": 0.27, "Eliteserien": 0.27,
    "RUS": 0.28,
}

LEAGUE_HOME_ADV = {
    "ENG": 1.10, "EPL": 1.10, "Premier League": 1.10, "Championship": 1.11, "ENG2": 1.11,
    "ESP": 1.12, "La Liga": 1.12, "LaLiga": 1.12,
    "FRA": 1.09, "Ligue 1": 1.09, "Ligue1": 1.09,
    "GER": 1.13, "Bundesliga": 1.13,
    "ITA": 1.11, "Serie A": 1.11, "SerieA": 1.11, "Serie B": 1.12, "ITA3": 1.11,
    "NED": 1.08, "Eredivisie": 1.08,
    "GRE": 1.18, "Super League": 1.18,
    "SWE": 1.14, "Allsvenskan": 1.14,
    "DEN": 1.11, "Superliga": 1.11,
    "NOR": 1.12, "Eliteserien": 1.12,
    "RUS": 1.15, "CZE": 1.10,
}

LEAGUE_DRAW_MULT = {
    "Serie B": 1.12, "ITA": 1.09, "ITA3": 1.10, "Ligue 1": 1.08, "Ligue1": 1.08, "FRA": 1.08,
    "EPL": 1.04, "ENG": 1.04, "Premier League": 1.04, "La Liga": 1.06, "LaLiga": 1.06, "ESP": 1.06,
    "Serie A": 1.07, "SerieA": 1.07, "Bundesliga": 1.02, "GER": 1.02,
    "Championship": 1.09, "ENG2": 1.09, "Eredivisie": 1.01, "NED": 1.01,
}


# ================= HELPERS & DIAGNOSTICS =================
IO_ERRORS = []
_IO_LOCK = threading.Lock()


def _record_io_error(ctx, exc):
    msg = f"[{datetime.now().isoformat(timespec='seconds')}] {ctx}: {type(exc).__name__}: {exc}"
    with _IO_LOCK:
        IO_ERRORS.append(msg)
        if len(IO_ERRORS) > 100:
            del IO_ERRORS[:-100]


def clamp_prob(p):
    return max(0.05, min(0.95, float(p)))


def num(v, default=0.0):
    """Float conversion that treats None/'' as *missing* (default) but keeps a real 0 as 0.

    The old `float(x or default)` pattern silently replaced a legitimate 0 (e.g. 0% growth) with the default."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return float(default)
    return float(v)


def json_safe(obj):
    """Recursively make an object strictly JSON-serialisable (NaN/Inf -> None, sets/tuples -> lists)."""
    if isinstance(obj, float):
        return obj if math.isfinite(obj) else None
    if isinstance(obj, dict):
        return {str(k): json_safe(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple, set)):
        return [json_safe(v) for v in obj]
    if isinstance(obj, (str, int, bool)) or obj is None:
        return obj
    return str(obj)


def eat_now():
    """Current East Africa Time (UTC+3) as a naive datetime, independent of the device time zone."""
    return (datetime.now(timezone.utc) + timedelta(hours=3)).replace(tzinfo=None)


def shannon_entropy(probs):
    h = 0.0
    for p in probs:
        if p > 1e-9:
            h -= p * math.log(p)
    return h


def _parse_ts_local_naive(ts_str):
    """Parse ISO timestamps (naive, Z, or offset-aware) into local naive datetime."""
    s = str(ts_str).strip()
    if s.endswith("Z"):
        s = s[:-1] + "+00:00"
    ts = datetime.fromisoformat(s)
    if ts.tzinfo is not None:
        ts = ts.astimezone().replace(tzinfo=None)
    return ts


def load_json(path, default=None):
    if not path:
        return default
    candidates = [app_path(path)]
    if os.path.isabs(str(path)) and str(path) not in candidates:
        candidates.append(str(path))
    elif not os.path.isabs(str(path)) and str(path) not in candidates:
        candidates.append(str(path))

    chosen = next((c for c in candidates if c and os.path.exists(c)), None)
    if not chosen:
        return default
    try:
        with open(chosen, "r", encoding="utf-8") as f:
            data = json.load(f)
            if default is None:
                return data
            return data if isinstance(data, type(default)) else default
    except Exception as exc:
        _record_io_error(f"load_json({chosen})", exc)
        return default


def save_json_atomic(path, data, max_records=2000):
    """Thread-safe atomic JSON write with direct-write fallback for restricted filesystems."""
    tmp = None
    resolved = app_path(path)
    try:
        if isinstance(data, list):
            data = data[-max_records:]
        elif isinstance(data, dict) and isinstance(data.get("lessons"), list):
            data = dict(data)
            data["lessons"] = data["lessons"][-max_records:]

        target_dir = os.path.dirname(os.path.abspath(resolved)) or "."
        os.makedirs(target_dir, exist_ok=True)
        payload = json.dumps(data, indent=2)

        with _IO_LOCK:
            try:
                fd, tmp = tempfile.mkstemp(dir=target_dir, suffix=".tmp")
                with os.fdopen(fd, "w", encoding="utf-8") as f:
                    f.write(payload)
                os.replace(tmp, resolved)
                tmp = None
                return True
            except Exception:
                if tmp and os.path.exists(tmp):
                    try:
                        os.remove(tmp)
                    except Exception:
                        pass
                    tmp = None
                with open(resolved, "w", encoding="utf-8") as f:
                    f.write(payload)
                return True
    except Exception as exc:
        _record_io_error(f"save_json_atomic({path})", exc)
        if tmp and os.path.exists(tmp):
            try:
                os.remove(tmp)
            except Exception:
                pass
        return False


def parse_win(v):
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(int(v))
    if isinstance(v, str):
        return v.strip().lower() in ("1", "true", "yes", "win", "won", "hit")
    return bool(v)


def poisson(lam, k):
    if lam <= 0:
        return 1.0 if k == 0 else 0.0
    return (lam ** k * math.exp(-lam)) / math.factorial(k)


def mean(xs):
    xs = list(xs)
    return sum(xs) / len(xs) if xs else 0.0


def stdev(xs):
    xs = list(xs)
    if len(xs) < 2:
        return 0.0
    m = mean(xs)
    return math.sqrt(sum((x - m) ** 2 for x in xs) / len(xs))


# ================= v5.3 - v5.8 UPGRADED PROTECTION, VALUATION, BUBBLE & REASONER =================
def understat_pick(home, away):
    """
    Understat Engine (30% weight in Tier1_ALL_PLUS_UNDERSTAT).
    home, away = {"npxG_per_game": float, "npxGA_per_game": float, "xPTS": float}
    Returns "1", "X", or "2" from Understat metrics.
    """
    if not isinstance(home, dict) or not isinstance(away, dict):
        return "X"
    h_xg_f = float(home.get("npxG_per_game", home.get("xg_for", 1.35)) or 1.35)
    h_xg_a = float(home.get("npxGA_per_game", home.get("xg_ag", 1.25)) or 1.25)
    a_xg_f = float(away.get("npxG_per_game", away.get("xg_for", 1.20)) or 1.20)
    a_xg_a = float(away.get("npxGA_per_game", away.get("xg_ag", 1.35)) or 1.35)
    h_xpts = float(home.get("xPTS", 0.0) or 0.0)
    a_xpts = float(away.get("xPTS", 0.0) or 0.0)

    home_xg = (h_xg_f + a_xg_a) / 2.0
    away_xg = (a_xg_f + h_xg_a) / 2.0
    edge = home_xg - away_xg
    xpts_diff = h_xpts - a_xpts

    if edge > 0.35:
        pick = "1"
    elif edge < -0.35:
        pick = "2"
    else:
        pick = "X"

    if pick == "X" and abs(xpts_diff) > 8.0:
        pick = "1" if xpts_diff > 0 else "2"
    return pick


def all_plus_understat_pick(votes):
    """
    Tier1_ALL_PLUS_UNDERSTAT Voting (100%):
    Understat 30% + Odds 25% + Form 25% + News 20%.
    Auto-reweights gracefully if any source is None/missing.
    """
    base_weights = {"understat": 0.30, "odds": 0.25, "form": 0.25, "news": 0.20}
    valid_votes = {
        k: str(v).strip().upper()
        for k, v in (votes or {}).items()
        if k in base_weights and str(v).strip().upper() in ("1", "X", "2")
    }
    if not valid_votes:
        return {
            "pick": "X",
            "scores": {"1": 0.0, "X": 1.0, "2": 0.0},
            "confidence": "LOW - NO VALID VOTES, SURVIVAL X",
            "strong": False,
        }

    total_w = sum(base_weights[k] for k in valid_votes)
    scores = {"1": 0.0, "X": 0.0, "2": 0.0}
    for source, pick in valid_votes.items():
        scores[pick] += base_weights[source] / total_w

    scores = {k: round(v, 4) for k, v in scores.items()}
    best = max(scores, key=scores.get)
    best_score = scores[best]

    if best_score < 0.45:
        return {
            "pick": "X",
            "scores": scores,
            "confidence": "LOW - SPLIT, SURVIVAL X",
            "strong": False,
        }

    return {
        "pick": best,
        "scores": scores,
        "confidence": f"{best_score * 100:.0f}% - {'STRONG' if best_score >= 0.70 else 'MEDIUM'}",
        "strong": best_score >= 0.70,
    }


class CircuitBreaker:
    """
    15% Circuit Breaker (auto-tightened to 12% on YELLOW / 10% on RED bubble).
    Persists tripped state to disk so restarts do not bypass loss protection.
    """

    def __init__(self, max_loss_pct=0.15, cooldown_seconds=3600, state_path="circuit_breaker.json"):
        self._lock = threading.Lock()
        self.max_loss_pct = float(max_loss_pct)
        self.cooldown_seconds = int(cooldown_seconds)
        self.state_path = state_path
        saved = load_json(state_path, {})
        try:
            saved_limit = float(saved.get("max_loss_pct", self.max_loss_pct))
            if 0.01 <= saved_limit <= 0.5:
                # Restore a bubble-tightened limit so a restart cannot silently loosen loss protection.
                self.max_loss_pct = saved_limit
        except (TypeError, ValueError, AttributeError):
            pass
        self.tripped = {
            str(k).upper(): float(v)
            for k, v in (saved.get("tripped") or {}).items()
            if isinstance(v, (int, float))
        }

    def _save(self):
        save_json_atomic(self.state_path, {
            "max_loss_pct": self.max_loss_pct,
            "cooldown_seconds": self.cooldown_seconds,
            "tripped": self.tripped,
        })

    def check(self, ticker, entry_price, current_price):
        with self._lock:
            t = str(ticker or "").strip().upper()
            entry = float(entry_price or 0.0)
            curr = float(current_price or 0.0)
            if not t or entry <= 0 or curr <= 0:
                return {"ticker": t, "action": "HOLD", "loss_pct": 0.0, "reason": "Invalid entry or current price"}

            loss = (curr - entry) / entry
            trip_price = entry * (1.0 - self.max_loss_pct)
            warn_threshold = -(self.max_loss_pct * 0.80)

            if t in self.tripped:
                elapsed = time.time() - self.tripped[t]
                if elapsed > self.cooldown_seconds:
                    del self.tripped[t]
                    self._save()
                else:
                    rem_min = max(1, int((self.cooldown_seconds - elapsed) // 60))
                    return {
                        "ticker": t,
                        "action": "BLOCKED",
                        "loss_pct": round(loss * 100.0, 2),
                        "trip_price": round(trip_price, 2),
                        "max_loss_pct": round(self.max_loss_pct * 100.0, 1),
                        "reason": f"{t} already TRIPPED ({rem_min}m cooldown left). No further SELL/BUY.",
                    }

            if loss <= -self.max_loss_pct:
                self.tripped[t] = time.time()
                self._save()
                return {
                    "ticker": t,
                    "action": "SELL_NOW_AND_TRIP",
                    "loss_pct": round(loss * 100.0, 2),
                    "trip_price": round(trip_price, 2),
                    "max_loss_pct": round(self.max_loss_pct * 100.0, 1),
                    "reason": f"LOSS LIMIT HIT: {t} down {loss * 100.0:.2f}% (limit -{self.max_loss_pct * 100.0:.0f}%). Sell once to cap loss, then BLOCK.",
                }

            if loss <= warn_threshold:
                return {
                    "ticker": t,
                    "action": "WARN",
                    "loss_pct": round(loss * 100.0, 2),
                    "trip_price": round(trip_price, 2),
                    "max_loss_pct": round(self.max_loss_pct * 100.0, 1),
                    "reason": f"WARNING: {t} down {loss * 100.0:.2f}%, breaker trips at {trip_price:.2f}",
                }

            return {
                "ticker": t,
                "action": "HOLD",
                "loss_pct": round(loss * 100.0, 2),
                "trip_price": round(trip_price, 2),
                "max_loss_pct": round(self.max_loss_pct * 100.0, 1),
                "reason": f"OK: {t} P&L {loss * 100.0:+.2f}% within -{self.max_loss_pct * 100.0:.0f}% limit.",
            }

    def reset(self, ticker):
        with self._lock:
            t = str(ticker or "").strip().upper()
            if t == "ALL":
                self.tripped.clear()
                self._save()
                return "ALL tickers RESET."
            if t in self.tripped:
                del self.tripped[t]
                self._save()
                return f"{t} RESET."
            return f"{t} was not tripped."


class BankrollManager:
    """
    2% Bankroll Rule — Never Lose Everything.
    Enforces max stake per ticket (2%), weekend spend cap (5%), and max consecutive losses (3).
    """

    def __init__(
        self,
        bankroll_kes=10000.0,
        max_per_ticket_pct=0.02,
        max_per_weekend_pct=0.05,
        max_loses_in_row=3,
        state_path="bankroll_state.json",
    ):
        self._lock = threading.Lock()
        self.state_path = state_path
        saved = load_json(state_path, None)
        if isinstance(saved, dict) and "bankroll" in saved:
            self.start_bankroll = float(saved.get("start_bankroll", bankroll_kes))
            self.bankroll = float(saved.get("bankroll", bankroll_kes))
            self.max_per_ticket_pct = float(saved.get("max_per_ticket_pct", max_per_ticket_pct))
            self.max_per_weekend_pct = float(saved.get("max_per_weekend_pct", max_per_weekend_pct))
            self.max_loses_in_row = int(saved.get("max_loses_in_row", max_loses_in_row))
            self.weekend_spent = float(saved.get("weekend_spent", 0.0))
            self.loses_in_row = int(saved.get("loses_in_row", 0))
        else:
            self.start_bankroll = float(bankroll_kes)
            self.bankroll = float(bankroll_kes)
            self.max_per_ticket_pct = float(max_per_ticket_pct)
            self.max_per_weekend_pct = float(max_per_weekend_pct)
            self.max_loses_in_row = int(max_loses_in_row)
            self.weekend_spent = 0.0
            self.loses_in_row = 0

    def _save(self):
        save_json_atomic(self.state_path, {
            "start_bankroll": round(self.start_bankroll, 2),
            "bankroll": round(self.bankroll, 2),
            "max_per_ticket_pct": self.max_per_ticket_pct,
            "max_per_weekend_pct": self.max_per_weekend_pct,
            "max_loses_in_row": self.max_loses_in_row,
            "weekend_spent": round(self.weekend_spent, 2),
            "loses_in_row": self.loses_in_row,
        })

    def max_stake_for_ticket(self):
        return round(max(0.0, self.bankroll) * self.max_per_ticket_pct, 2)

    def max_weekend_budget(self):
        return round(max(0.0, self.bankroll) * self.max_per_weekend_pct, 2)

    def can_bet(self, stake):
        with self._lock:
            st = float(stake or 0.0)
            if st <= 0:
                return False, "BLOCKED: Stake must be > 0 KES."
            if self.bankroll <= 0:
                return False, "BLOCKED: Bankroll is 0 KES."
            if self.loses_in_row >= self.max_loses_in_row:
                return False, f"STOP: {self.loses_in_row} losses in a row. No chase. Stop for weekend."
            max_t = self.max_stake_for_ticket()
            if st > max_t:
                return False, f"BLOCKED: Stake {st:.2f} > max {max_t:.2f} ({self.max_per_ticket_pct * 100:.1f}% of {self.bankroll:.2f})"
            max_wk = self.max_weekend_budget()
            if self.weekend_spent + st > max_wk + 1e-6:
                return False, f"BLOCKED: Weekend limit {max_wk:.2f} exceeded (already spent {self.weekend_spent:.2f})."
            return True, "OK"

    def record_result(self, stake, won, payout=0.0):
        with self._lock:
            st = max(0.0, float(stake or 0.0))
            pay = max(0.0, float(payout or 0.0))
            self.weekend_spent = round(self.weekend_spent + st, 2)
            if parse_win(won):
                self.bankroll = round(self.bankroll + (pay - st), 2)
                self.loses_in_row = 0
            else:
                self.bankroll = round(max(0.0, self.bankroll - st), 2)
                self.loses_in_row += 1
            self._save()
            return f"Bankroll: {self.bankroll:.2f} | Loses in row: {self.loses_in_row} | Weekend spent: {self.weekend_spent:.2f}"

    def reset_weekend(self, new_bankroll=None):
        with self._lock:
            if new_bankroll is not None and float(new_bankroll) > 0:
                self.bankroll = float(new_bankroll)
                self.start_bankroll = float(new_bankroll)
            self.weekend_spent = 0.0
            self.loses_in_row = 0
            self._save()
            return self.status()

    def status(self):
        return {
            "start_bankroll": round(self.start_bankroll, 2),
            "bankroll": round(self.bankroll, 2),
            "max_per_ticket_pct": self.max_per_ticket_pct,
            "max_per_weekend_pct": self.max_per_weekend_pct,
            "max_stake_kes": self.max_stake_for_ticket(),
            "max_weekend_kes": self.max_weekend_budget(),
            "weekend_spent": round(self.weekend_spent, 2),
            "loses_in_row": self.loses_in_row,
            "max_loses_in_row": self.max_loses_in_row,
        }


@dataclass
class BubbleSignal:
    name: str
    triggered: bool
    value: float
    threshold: float
    detail: str


class BubbleDetector:
    """
    v5.4 Bubble Warning Dashboard:
    Tracks 5 macro & market signals from Dot-Com / 2008 / 2020.
    Auto-tightens CircuitBreaker + BankrollManager on YELLOW (2/5) and RED (3+/5).
    """

    def __init__(self, circuit_breaker, bankroll_mgr):
        self.cb = circuit_breaker
        self.bankroll = bankroll_mgr
        self.history = []

    def check_all(self, data: dict):
        data = data or {}
        signals = []

        nasi_pe = num(data.get("nasi_pe"), 11.2)
        signals.append(BubbleSignal(
            name="1. Valuations Too High",
            triggered=nasi_pe > 15.0,
            value=round(nasi_pe, 2),
            threshold=15.0,
            detail=f"NASI P/E {nasi_pe:.1f}x vs danger 15x. Dot-com was 200x, 2020 CAPE was 31x.",
        ))

        margin_chg = num(data.get("margin_debt_change_pct"), 8.0)
        signals.append(BubbleSignal(
            name="2. Too Much Debt / Leverage",
            triggered=margin_chg > 20.0,
            value=round(margin_chg, 2),
            threshold=20.0,
            detail=f"Margin debt +{margin_chg:.1f}% YoY. 2008 banks were 31:1 leveraged.",
        ))

        ipo_jump = num(data.get("ipo_day1_jump_pct"), 15.0)
        signals.append(BubbleSignal(
            name="3. Everyone Speculating",
            triggered=ipo_jump > 80.0,
            value=round(ipo_jump, 2),
            threshold=80.0,
            detail=f"Avg IPO Day-1 jump {ipo_jump:.0f}%. Dot-com was 200-300%.",
        ))

        cbk_chg = num(data.get("cbk_rate_change_6m"), -0.5)
        signals.append(BubbleSignal(
            name="4. Rates Rising / Liquidity Drying",
            triggered=cbk_chg >= 1.5,
            value=round(cbk_chg, 2),
            threshold=1.5,
            detail=f"CBK {cbk_chg:+.2f}pp in 6 months. Fed hiked 4.75%->6.5% in 2000, 1%->5.25% in 2008.",
        ))

        tbill_91 = num(data.get("t_bill_91d"), SUN.get("tbill_91", 8.75))
        bond_10y = num(data.get("bond_10y"), 13.2)
        spread = round(tbill_91 - bond_10y, 2)
        signals.append(BubbleSignal(
            name="5. Yield Curve Inverted / 'This Time Is Different'",
            triggered=spread > 0.0,
            value=spread,
            threshold=0.0,
            detail=f"91-day {tbill_91:.2f}% vs 10Y {bond_10y:.2f}% = spread {spread:+.2f}pp. Inverted in 2006 & Aug 2019 before crashes.",
        ))

        triggered_count = sum(1 for s in signals if s.triggered)
        if triggered_count >= 3:
            level = "RED"
        elif triggered_count == 2:
            level = "YELLOW"
        else:
            level = "GREEN"

        actions = self.apply_action(level, triggered_count)
        result = {
            "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "level": level,
            "score": f"{triggered_count}/5",
            "triggered_count": triggered_count,
            "signals": [asdict(s) for s in signals],
            "actions": actions,
            "breaker_pct": round(self.cb.max_loss_pct * 100.0, 1),
            "ticket_stake_pct": round(self.bankroll.max_per_ticket_pct * 100.0, 2),
            "weekend_limit_pct": round(self.bankroll.max_per_weekend_pct * 100.0, 1),
        }
        self.history.append(result)
        if len(self.history) > 100:
            del self.history[:-100]
        return result

    def apply_action(self, level, count=0):
        """Auto-tighten CircuitBreaker + BankrollManager based on Bubble regime."""
        if level == "RED":
            self.cb.max_loss_pct = 0.10
            self.bankroll.max_per_ticket_pct = 0.005
            self.bankroll.max_per_weekend_pct = 0.01
            self.cb._save()
            self.bankroll._save()
            return [
                "RED - STRONG SIGNAL - 3+/5 signs",
                "ACTION 1: Circuit Breaker TIGHTENED 15% -> 10%",
                "ACTION 2: Max stake CUT 2% -> 0.5% per ticket",
                "ACTION 3: Weekend limit CUT 5% -> 1%",
                "ACTION 4: BLOCK new BUYS - only SELL / HOLD allowed",
                "ACTION 5: TAKE PROFIT on winners, move to CASH / T-bills",
                "ACTION 6: Mega Jackpot: Play only STRONG picks, rest = X (survival)",
            ]
        elif level == "YELLOW":
            self.cb.max_loss_pct = 0.12
            self.bankroll.max_per_ticket_pct = 0.01
            self.bankroll.max_per_weekend_pct = 0.03
            self.cb._save()
            self.bankroll._save()
            return [
                "YELLOW - CAUTION - 2/5 signs",
                "ACTION 1: Circuit Breaker 15% -> 12%",
                "ACTION 2: Max stake 2% -> 1%",
                "ACTION 3: No new large positions, trim winners 25%",
                "ACTION 4: Mega: No chasing, keep survival X on split games",
            ]
        else:
            self.cb.max_loss_pct = 0.15
            self.bankroll.max_per_ticket_pct = 0.02
            self.bankroll.max_per_weekend_pct = 0.05
            self.cb._save()
            self.bankroll._save()
            return [
                "GREEN - NORMAL - 0-1/5 signs",
                "ACTION: Normal mode - 15% breaker, 2% stake, play locked code",
            ]

    def print_dashboard(self, result):
        print(f"\n===== BUBBLE DASHBOARD {result['date']} - {result['level']} ({result['score']}) =====")
        for s in result["signals"]:
            icon = "[RED]" if s["triggered"] else "[OK]"
            print(f"{icon} {s['name']}: {s['value']} (danger > {s['threshold']}) - {s['detail']}")
        print("--- AUTO ACTIONS ---")
        for a in result["actions"]:
            print(a)


class BubbleAutoUpdater:
    """
    v5.7/v5.8 Auto-updates Bubble Dashboard daily at 18:00 EAT (or on-demand).
    Uses resilient SSL fetching and safely falls back to verified baseline values when offline.
    """

    def __init__(self, detector, fetch_func=None, status_path="bubble_status.json", allow_network=True):
        self.detector = detector
        self.fetch_func = fetch_func or self.fetch_nse_cbk_data
        self.status_path = status_path
        self.allow_network = bool(allow_network)
        self.last_result = load_json(status_path, None)
        self.running = False
        self._thread = None
        self._stop_evt = threading.Event()

    def fetch_nse_cbk_data(self):
        """Fetch live CBK / NSE indicators with resilient offline fallback."""
        base = {
            "nasi_pe": 11.2,
            "margin_debt_change_pct": 8.0,
            "ipo_day1_jump_pct": 15.0,
            "cbk_rate_change_6m": -0.5,
            "t_bill_91d": float(SUN.get("tbill_91", 8.75)),
            "bond_10y": 13.2,
            "source": "NSE/CBK Verified Baseline (Offline-Safe)",
            "fetched_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        }
        if not self.allow_network:
            return base
        try:
            with _urlopen_resilient("https://www.centralbank.go.ke/", timeout=5) as resp:
                html = resp.read().decode("utf-8", errors="ignore")
                m_cbr = re.search(r"Central Bank Rate[^0-9]{0,40}(\d{1,2}\.\d{1,2})\s*%", html, re.I)
                m_91 = re.search(r"91-?Day[^0-9]{0,40}(\d{1,2}\.\d{1,3})\s*%", html, re.I)
                if m_cbr:
                    live_cbr = float(m_cbr.group(1))
                    base["cbk_rate_change_6m"] = round(live_cbr - 9.25, 2)
                    base["source"] = "CBK Live Internet + NSE Baseline"
                if m_91:
                    base["t_bill_91d"] = float(m_91.group(1))
                    base["source"] = "CBK Live Internet + NSE Baseline"
        except Exception as exc:
            _record_io_error("BubbleAutoUpdater.fetch_nse_cbk_data", exc)
        return base

    def run_once(self, override_data=None):
        data = dict(self.fetch_func() or {})
        if isinstance(override_data, dict):
            for k, v in override_data.items():
                if v is not None and v != "":
                    try:
                        data[k] = float(v)
                    except (TypeError, ValueError):
                        data[k] = v
            data["source"] = override_data.get("source", "Manual Dashboard Check")
            data["fetched_at"] = datetime.now().strftime("%Y-%m-%d %H:%M")

        result = self.detector.check_all(data)
        result["data"] = data
        self.last_result = result
        self._save(result, data)
        return result

    def _save(self, result, data):
        save_json_atomic(self.status_path, {
            "date": result["date"],
            "level": result["level"],
            "score": result["score"],
            "triggered_count": result["triggered_count"],
            "signals": result["signals"],
            "actions": result["actions"],
            "breaker_pct": result["breaker_pct"],
            "ticket_stake_pct": result["ticket_stake_pct"],
            "weekend_limit_pct": result["weekend_limit_pct"],
            "data": data,
        })

    def start_daily_auto(self, hour=18, minute=0):
        if self.running and self._thread and self._thread.is_alive():
            return f"Bubble auto-update already running (daily at {hour:02d}:{minute:02d} EAT)"
        self.running = True
        self._stop_evt.clear()

        def loop():
            while self.running and not self._stop_evt.is_set():
                now = eat_now()  # scheduler is documented as 18:00 EAT; do not depend on the phone's time zone
                if now.hour == hour and now.minute == minute:
                    try:
                        self.run_once()
                    except Exception as exc:
                        _record_io_error("BubbleAutoUpdater.loop", exc)
                    if self._stop_evt.wait(61):
                        break
                if self._stop_evt.wait(20):
                    break

        self._thread = threading.Thread(target=loop, daemon=True)
        self._thread.start()
        return f"Bubble auto-update started - will run daily at {hour:02d}:{minute:02d} EAT"

    def stop(self):
        self.running = False
        self._stop_evt.set()


class NSEPriceProvider:
    """Fetches NSE (.NR) and US ticker prices with caching and safe fallback."""

    def __init__(self, cache_path="nse_prices_cache.json", ttl_seconds=60, timeout=7, allow_network=True):
        self.cache_path = cache_path
        self.ttl_seconds = int(ttl_seconds)
        self.timeout = float(timeout)
        self.allow_network = bool(allow_network)
        self.cache = load_json(cache_path, {})
        self._lock = threading.Lock()

    @staticmethod
    def _normalize_symbol(ticker):
        t = str(ticker or "").strip().upper()
        if not t:
            return "SCOM.NR"
        if "." not in t and t in ("SCOM", "EQTY", "KCB", "COOP", "EABL", "DTB", "KPLC", "SASN", "BAT", "NCBA"):
            return f"{t}.NR"
        return t

    def _from_yahoo_chart(self, symbol):
        url = f"https://query1.finance.yahoo.com/v8/finance/chart/{urllib.parse.quote(symbol)}?interval=1d&range=5d"
        with _urlopen_resilient(url, timeout=self.timeout) as resp:
            payload = json.loads(resp.read().decode("utf-8", errors="replace"))
        result = ((payload.get("chart") or {}).get("result") or [None])[0]
        if not result:
            return None
        meta = result.get("meta") or {}
        price = meta.get("regularMarketPrice")
        prev_close = meta.get("chartPreviousClose") or meta.get("previousClose")
        if price is None:
            closes = (((result.get("indicators") or {}).get("quote") or [{}])[0]).get("close") or []
            valid_closes = [float(c) for c in closes if c is not None]
            if not valid_closes:
                return None
            price = valid_closes[-1]
        price_f = round(float(price), 2)
        prev_f = float(prev_close) if prev_close else price_f
        chg_pct = round(((price_f - prev_f) / prev_f) * 100.0, 2) if prev_f else 0.0
        return {
            "ticker": symbol,
            "price": price_f,
            "prev_close": round(prev_f, 2),
            "change_pct": chg_pct,
            "currency": meta.get("currency") or ("KES" if symbol.endswith(".NR") else "USD"),
            "source": "yahoo_chart",
            "fetched_at": datetime.now().isoformat(timespec="seconds"),
        }

    def get_price(self, ticker, force_refresh=False):
        symbol = self._normalize_symbol(ticker)
        now_ts = time.time()
        with self._lock:
            cached = self.cache.get(symbol)
        if not force_refresh and isinstance(cached, dict):
            if (now_ts - float(cached.get("cached_ts", 0))) <= self.ttl_seconds:
                return {**cached, "from_cache": True}

        if self.allow_network:
            try:
                quote = self._from_yahoo_chart(symbol)
                if quote:
                    record = {**quote, "cached_ts": now_ts}
                    with self._lock:
                        self.cache[symbol] = record
                        snapshot = dict(self.cache)
                    save_json_atomic(self.cache_path, snapshot)
                    return {**record, "from_cache": False}
            except Exception as exc:
                _record_io_error(f"NSEPriceProvider.get_price({symbol})", exc)

        if isinstance(cached, dict) and "price" in cached:
            return {**cached, "from_cache": True, "stale": True}

        fallback_map = {
            "SCOM.NR": float(SUN.get("scom", 34.40)),
            "EQTY.NR": float(SUN.get("eqty", 99.00)),
            "KCB.NR": float(SUN.get("kcb", 89.50)),
        }
        currency = "KES" if symbol.endswith(".NR") else "USD"
        if symbol not in fallback_map:
            # Never invent a price for a symbol we know nothing about (the old code returned 18.65).
            return {
                "ticker": symbol,
                "price": None,
                "change_pct": None,
                "currency": currency,
                "source": "unavailable",
                "error": "No live or cached price for this symbol. Enable Internet and retry.",
                "fetched_at": datetime.now().isoformat(timespec="seconds"),
                "from_cache": False,
            }
        return {
            "ticker": symbol,
            "price": fallback_map[symbol],
            "change_pct": 0.0,
            "currency": currency,
            "source": "sun_baseline_fallback",
            "stale": True,
            "note": "Offline baseline snapshot, not a live quote.",
            "fetched_at": datetime.now().isoformat(timespec="seconds"),
            "from_cache": False,
        }


class FairValueCalculator:
    """
    v5.6 Fair Value Calculator:
    Combined = DCF (50%) + P/E Multiple (30%) + Dividend Discount (20%).
    Buy Zone = 15% Margin of Safety below Fair Value; Sell Zone = +10% above Fair Value.
    """

    def dcf(
        self,
        fcf_billions,
        fcf_growth_pct,
        discount_rate_pct,
        years=5,
        terminal_growth_pct=3.0,
        shares_outstanding_billions=1.0,
        net_debt_billions=0.0,
    ):
        fcf_b = float(fcf_billions)
        r = float(discount_rate_pct) / 100.0
        g = float(fcf_growth_pct) / 100.0
        tg = float(terminal_growth_pct) / 100.0
        shares = float(shares_outstanding_billions)
        net_debt = float(net_debt_billions)
        yrs = max(1, int(years))

        if shares <= 0:
            return {"method": "DCF", "fair_value": None, "note": "shares_outstanding_billions must be > 0"}
        if r <= tg:
            return {"method": "DCF", "fair_value": None, "note": "discount_rate_pct must exceed terminal_growth_pct"}

        total_pv = 0.0
        fcf_last = fcf_b
        for t in range(1, yrs + 1):
            fcf_t = fcf_b * ((1.0 + g) ** t)
            total_pv += fcf_t / ((1.0 + r) ** t)
            fcf_last = fcf_t

        fcf_terminal = fcf_last * (1.0 + tg)
        terminal_value = fcf_terminal / (r - tg)
        pv_terminal = terminal_value / ((1.0 + r) ** yrs)

        equity_value = total_pv + pv_terminal - net_debt
        fair_value_per_share = equity_value / shares
        if fair_value_per_share <= 0:
            return {"method": "DCF", "fair_value": None, "note": "Negative equity value after net debt"}

        return {
            "method": "DCF",
            "fair_value": round(fair_value_per_share, 2),
            "equity_value_B": round(equity_value, 2),
            "pv_fcf_5y_B": round(total_pv, 2),
            "pv_terminal_B": round(pv_terminal, 2),
        }

    def pe_multiple(self, eps, fair_pe):
        eps_v = float(eps)
        pe_v = float(fair_pe)
        if eps_v <= 0 or pe_v <= 0:
            return {"method": "P/E", "fair_value": None, "note": "EPS and Fair P/E must be > 0"}
        return {
            "method": "P/E",
            "fair_value": round(eps_v * pe_v, 2),
            "eps": eps_v,
            "fair_pe": pe_v,
        }

    def dividend_discount(self, dividend_next_year, required_return_pct, dividend_growth_pct):
        div_v = float(dividend_next_year)
        r = float(required_return_pct) / 100.0
        g = float(dividend_growth_pct) / 100.0
        if div_v <= 0 or r <= g:
            return {"method": "Dividend", "fair_value": None, "note": "Dividend must be > 0 and r must be > g"}
        fv = div_v / (r - g)
        return {
            "method": "Dividend",
            "fair_value": round(fv, 2),
            "dividend": div_v,
            "r": required_return_pct,
            "g": dividend_growth_pct,
        }

    def combined_fair_value(self, dcf_fv=None, pe_fv=None, div_fv=None, current_price=None, ticker=""):
        parts = []
        weights = []
        labels = []
        if dcf_fv is not None and float(dcf_fv) > 0:
            parts.append(float(dcf_fv))
            weights.append(0.50)
            labels.append("DCF")
        if pe_fv is not None and float(pe_fv) > 0:
            parts.append(float(pe_fv))
            weights.append(0.30)
            labels.append("P/E")
        if div_fv is not None and float(div_fv) > 0:
            parts.append(float(div_fv))
            weights.append(0.20)
            labels.append("Dividend")

        if not parts:
            return {"error": "Need at least 1 valid valuation method (DCF, P/E, or Dividend)"}

        total_w = sum(weights)
        norm_weights = [round(w / total_w, 4) for w in weights]
        fair_value = round(sum(p * (w / total_w) for p, w in zip(parts, weights)), 2)

        buy_zone = round(fair_value * 0.85, 2)
        sell_zone = round(fair_value * 1.10, 2)

        result = {
            "ticker": str(ticker or "").strip().upper(),
            "fair_value": fair_value,
            "dcf": dcf_fv,
            "pe": pe_fv,
            "dividend": div_fv,
            "methods_used": labels,
            "weights_used": norm_weights,
            "buy_zone": buy_zone,
            "sell_zone": sell_zone,
            "margin_of_safety": "15%",
        }

        if current_price is not None and float(current_price) > 0:
            cp = float(current_price)
            upside = ((fair_value - cp) / cp) * 100.0
            result["current_price"] = round(cp, 2)
            result["upside_pct"] = round(upside, 2)
            if cp <= buy_zone:
                result["signal"] = "BUY - Cheap, in Buy Zone"
            elif cp <= fair_value:
                result["signal"] = "HOLD - Fair, wait for Buy Zone"
            elif cp <= sell_zone:
                result["signal"] = "HOLD - Fairly priced / Slightly overvalued"
            else:
                result["signal"] = "SELL / AVOID - Overvalued, above Sell Zone"
            result["if_buy_at_buy_zone_breaker_trip"] = round(buy_zone * 0.85, 2)

        return result


class QuantReasoner:
    """
    v5.5 AI Reasoning Engine:
    Chain-of-Thought + Test-Time Compute (Self-Consistency Multi-Path Voting) + Tools.
    Integrates with BubbleDetector and CircuitBreaker.
    """

    def __init__(self, bubble_detector=None):
        self.bubble_detector = bubble_detector
        self.last_reasoning = ""

    def tool_check(self, game_or_stock, votes):
        if not isinstance(votes, dict):
            return {"ok": False, "warning": "MISSING DATA - Invalid votes payload. Return X / HOLD."}
        valid = {k: v for k, v in votes.items() if str(v or "").strip().upper() in ("1", "X", "2")}
        if len(valid) < 3:
            return {"ok": False, "warning": "MISSING DATA - Fewer than 3 tools voted. Don't guess. Return X / HOLD."}
        if str(votes.get("understat") or "").strip().upper() not in ("1", "X", "2"):
            return {"ok": True, "warning": "Understat NO DATA for this league - using Odds+Form+News only."}
        return {"ok": True, "warning": "All 4 tools checked (Understat+Odds+Form+News)."}

    def tool_bubble(self, bubble_data=None):
        if not self.bubble_detector:
            return "GREEN - No bubble detector attached"
        if bubble_data:
            result = self.bubble_detector.check_all(bubble_data)
            return f"{result['level']} ({result['score']})"
        if self.bubble_detector.history:
            last = self.bubble_detector.history[-1]
            return f"{last['level']} ({last['score']})"
        return "GREEN (0/5)"

    def reason_mega_pick(self, game_name, votes, bubble_data=None, n_paths=5):
        n_paths = max(1, min(25, int(n_paths or 5)))
        clean_votes = {
            k: (str(v).strip().upper() if str(v or "").strip().upper() in ("1", "X", "2") else None)
            for k, v in (votes or {}).items()
        }
        tool_status = self.tool_check(game_name, clean_votes)
        bubble = self.tool_bubble(bubble_data)

        if not tool_status["ok"]:
            cot = (
                f"REASONING for {game_name}:\n"
                f"Step 1 - TOOLS CHECK: {tool_status['warning']}\n"
                f"Step 2 - BUBBLE: {bubble}\n"
                f"DECISION: X (Survival fallback due to missing data)"
            )
            self.last_reasoning = cot
            return {
                "game": game_name,
                "pick": "X",
                "confidence": "0%",
                "votes": clean_votes,
                "paths_voted": {"1": 0, "X": n_paths, "2": 0},
                "bubble": bubble,
                "tool_status": tool_status,
                "reasoning": cot,
                "strong": False,
            }

        paths = [self._one_reasoning_path(game_name, clean_votes, i) for i in range(n_paths)]
        counts = {"1": 0, "X": 0, "2": 0}
        for p in paths:
            counts[p["pick"]] += 1

        best_pick = max(counts, key=counts.get)
        confidence = counts[best_pick] / float(n_paths)

        if "RED" in bubble and confidence < 0.8:
            best_pick = "X"
            confidence = 1.0

        cot = self._build_cot(game_name, clean_votes, paths, counts, best_pick, confidence, bubble, tool_status)
        self.last_reasoning = cot
        return {
            "game": game_name,
            "pick": best_pick,
            "confidence": f"{confidence * 100:.0f}%",
            "votes": clean_votes,
            "paths_voted": counts,
            "bubble": bubble,
            "tool_status": tool_status,
            "reasoning": cot,
            "strong": confidence >= 0.8,
        }

    def _one_reasoning_path(self, game_name, votes, path_id):
        styles = [
            ("Path 0 (xG-First)", {"understat": 0.50, "odds": 0.20, "form": 0.15, "news": 0.15}),
            ("Path 1 (Odds-First)", {"understat": 0.15, "odds": 0.50, "form": 0.20, "news": 0.15}),
            ("Path 2 (Form-First)", {"understat": 0.20, "odds": 0.20, "form": 0.45, "news": 0.15}),
            ("Path 3 (News-First)", {"understat": 0.20, "odds": 0.20, "form": 0.15, "news": 0.45}),
            ("Path 4 (Balanced Locked)", {"understat": 0.30, "odds": 0.25, "form": 0.25, "news": 0.20}),
        ]
        style_name, base_w = styles[path_id % len(styles)]
        valid_keys = [k for k, v in votes.items() if v in ("1", "X", "2") and k in base_w]
        w_sum = sum(base_w[k] for k in valid_keys) or 1.0

        scores = {"1": 0.0, "X": 0.0, "2": 0.0}
        for k in valid_keys:
            scores[votes[k]] += base_w[k] / w_sum
        scores = {k: round(v, 3) for k, v in scores.items()}

        best = max(scores, key=scores.get)
        if scores[best] < 0.45:
            best = "X"

        return {"path": path_id, "pick": best, "scores": scores, "style": style_name}

    def _build_cot(self, game_name, votes, paths, counts, best, conf, bubble, tool_status):
        cot = f"REASONING for {game_name}:\n"
        cot += f"Step 1 - TOOLS CHECK: {tool_status['warning']}\n"
        cot += f"Step 2 - DATA: Understat={votes.get('understat')} | Odds={votes.get('odds')} | Form={votes.get('form')} | News={votes.get('news')}\n"
        cot += f"Step 3 - BUBBLE: {bubble}\n"
        cot += f"Step 4 - TEST-TIME COMPUTE: Generated {len(paths)} paths, voted: {counts}\n"
        for p in paths:
            cot += f"  - {p['style']}: {p['pick']} (scores {p['scores']})\n"
        cot += f"Step 5 - SELF-CHECK: Majority says {best} with {conf * 100:.0f}% agreement. "
        if conf < 0.6:
            cot += "Low agreement -> Survival X.\n"
        else:
            cot += "High agreement -> Trust it.\n"
        cot += f"DECISION: {best}"
        return cot

    def reason_stock(self, ticker, entry, current, fair_value, bubble_data=None):
        t = str(ticker or "").strip().upper()
        ent = float(entry or 0.0)
        curr = float(current or 0.0)
        fv = float(fair_value or 0.0)
        loss_pct = ((curr - ent) / ent * 100.0) if ent > 0 else 0.0
        upside = ((fv - curr) / curr * 100.0) if curr > 0 else 0.0
        bubble_str = self.tool_bubble(bubble_data)
        breaker_pct = self.bubble_detector.cb.max_loss_pct if self.bubble_detector else 0.15
        trip_price = ent * (1.0 - breaker_pct)

        cot = f"REASONING for {t}:\n"
        cot += f"Step 1 - VALUATION: Current {curr:.2f} vs Fair Value {fv:.2f} = {upside:+.1f}% upside\n"
        cot += f"Step 2 - RISK: Entry {ent:.2f} -> Current {curr:.2f} = {loss_pct:+.1f}% P&L\n"
        cot += f"Step 3 - CIRCUIT BREAKER: Trip at {trip_price:.2f} (-{breaker_pct * 100:.0f}% limit). Current {curr:.2f} vs Trip {trip_price:.2f}\n"
        cot += f"Step 4 - BUBBLE: {bubble_str}\n"

        if loss_pct <= -(breaker_pct * 100.0):
            decision = "SELL_NOW_AND_TRIP"
            cot += f"Step 5 - DECISION: Loss hit -{breaker_pct * 100:.0f}% -> SELL once to cap loss, then BLOCK.\n"
        elif "RED" in bubble_str:
            decision = "BLOCK_BUY / HOLD_CASH"
            cot += "Step 5 - DECISION: Bubble regime is RED -> Block new BUYS, protect capital.\n"
        elif upside > 20.0 and loss_pct > -(breaker_pct * 100.0 * 0.75):
            decision = "BUY / HOLD"
            cot += f"Step 5 - DECISION: Upside {upside:.1f}% > 20% and loss within safety buffer -> BUY / HOLD.\n"
        elif upside < 0.0:
            decision = "AVOID / SELL"
            cot += f"Step 5 - DECISION: Price above fair value ({upside:.1f}%) -> Overvalued, avoid/trim.\n"
        else:
            decision = "HOLD"
            cot += "Step 5 - DECISION: Not cheap enough for margin of safety, not dangerous enough -> HOLD.\n"

        self.last_reasoning = cot
        return {
            "ticker": t,
            "decision": decision,
            "loss_pct": round(loss_pct, 2),
            "upside_pct": round(upside, 2),
            "trip_price": round(trip_price, 2),
            "bubble": bubble_str,
            "reasoning": cot,
        }


class FairValueTab:
    """
    v5.7 Fair Value Tab:
    Computes combined Fair Value, auto-feeds QuantReasoner, links CircuitBreaker trip price,
    and saves results persistently.
    """

    def __init__(self, calc, reasoner, breaker=None, save_path="fair_values.json"):
        self.calc = calc
        self.reasoner = reasoner
        self.breaker = breaker
        self.save_path = save_path
        self.saved = load_json(save_path, {})
        self._lock = threading.Lock()

    def calculate(
        self,
        ticker,
        current_price,
        eps=None,
        fair_pe=5.5,
        dividend_next=None,
        r_pct=15,
        g_pct=4,
        fcf_billions=None,
        fcf_growth=6,
        discount=15,
        shares_billions=1.0,
        net_debt_billions=0.0,
    ):
        t = str(ticker or "").strip().upper()
        cp = num(current_price, 0.0)
        notes = []

        dcf_fv = None
        if fcf_billions is not None and fcf_billions != "":
            dcf_res = self.calc.dcf(
                fcf_billions=float(fcf_billions),
                fcf_growth_pct=num(fcf_growth, 6.0),
                discount_rate_pct=num(discount, 15.0),
                shares_outstanding_billions=num(shares_billions, 1.0),
                net_debt_billions=num(net_debt_billions, 0.0),
            )
            dcf_fv = dcf_res.get("fair_value")
            if dcf_fv is None:
                notes.append(f"DCF skipped: {dcf_res.get('note', 'invalid inputs')}")

        pe_fv = None
        if eps is not None and eps != "":
            pe_res = self.calc.pe_multiple(eps=float(eps), fair_pe=num(fair_pe, 5.5))
            pe_fv = pe_res.get("fair_value")
            if pe_fv is None:
                notes.append(f"P/E skipped: {pe_res.get('note', 'invalid inputs')}")

        div_fv = None
        if dividend_next is not None and dividend_next != "":
            div_res = self.calc.dividend_discount(
                dividend_next_year=float(dividend_next),
                required_return_pct=num(r_pct, 15.0),
                dividend_growth_pct=num(g_pct, 4.0),
            )
            div_fv = div_res.get("fair_value")
            if div_fv is None:
                notes.append(f"Dividend model skipped: {div_res.get('note', 'invalid inputs')}")

        result = self.calc.combined_fair_value(
            dcf_fv=dcf_fv,
            pe_fv=pe_fv,
            div_fv=div_fv,
            current_price=cp,
            ticker=t,
        )
        if "error" in result:
            if notes:
                result["notes"] = notes
            return result
        if notes:
            result["notes"] = notes

        reason = self.reasoner.reason_stock(
            ticker=t,
            entry=cp,
            current=cp,
            fair_value=result["fair_value"],
        )
        result["reasoner_decision"] = reason["decision"]
        result["reasoning"] = reason["reasoning"]
        breaker_pct = self.breaker.max_loss_pct if self.breaker else 0.15
        result["auto_breaker_trip_if_buy_at_buy_zone"] = round(result["buy_zone"] * (1.0 - breaker_pct), 2)
        result["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M")

        with self._lock:
            self.saved[t] = result
            snapshot = dict(self.saved)
        save_json_atomic(self.save_path, snapshot)
        return result

    def print_card(self, result):
        if "error" in result:
            print("FairValue Error:", result["error"])
            return
        print(f"\n===== {result['ticker']} FAIR VALUE =====")
        print(f"Current: {result['current_price']} | Fair Value: {result['fair_value']}")
        print(f"Buy Zone (15% safety): <= {result['buy_zone']}")
        print(f"Sell Zone: >= {result['sell_zone']}")
        print(f"Upside: {result['upside_pct']}%")
        print(f"Signal: {result['signal']}")
        print(f"Reasoner: {result['reasoner_decision']}")
        print(f"If you buy at Buy Zone, Breaker trips at: {result['auto_breaker_trip_if_buy_at_buy_zone']}")
        print(result["reasoning"])


# ================= SELF-LEARNING (HARDENED) =================
class SelfLearningEngine:
    BASE_PENALTIES = {"SCOM.NR": 0.03, "EQTY.NR": 0.0, "KCB.NR": 0.0, "NVDA": 0.0}

    def __init__(self, experience_path="experience.json", min_prob=MIN_PROB, save_on_init=False):
        self.experience_path = experience_path
        self.min_prob = float(min_prob)
        self.calibration_offset = 0.0
        self.ticker_penalty = dict(self.BASE_PENALTIES)
        self.weights = {}
        self.bias = 0.0
        self.feature_stats = {}
        self._feature_keys = None
        raw = load_json(experience_path, None)
        if isinstance(raw, dict):
            self.weights = raw.get("weights", {}) or {}
            self.bias = float(raw.get("bias", 0.0) or 0.0)
            self.feature_stats = raw.get("feature_stats", {}) or {}
            self._feature_keys = raw.get("feature_keys")
            if isinstance(raw.get("ticker_penalty"), dict):
                self.ticker_penalty.update(raw["ticker_penalty"])
            lessons = raw.get("lessons", [])
        elif isinstance(raw, list):
            lessons = raw
        else:
            lessons = []
        self.experience = [self._normalize(r) for r in lessons if isinstance(r, dict)]
        if len(self.experience) >= 20:
            self.learn_from_experience(persist=save_on_init)

    @staticmethod
    def _normalize(rec):
        prob = float(rec.get("prob", rec.get("predicted", 0.5)))
        win = parse_win(rec.get("win", rec.get("outcome", rec.get("hit", False))))
        err = float(rec.get("error", prob - (1.0 if win else 0.0)))
        ts = rec.get("timestamp") or datetime.now().isoformat()
        return {
            "timestamp": str(ts),
            "ticker": str(rec.get("ticker", "UNKNOWN")),
            "prob": round(prob, 4),
            "win": win,
            "net": float(rec.get("net", 0.0)),
            "error": round(err, 4),
            "reason": str(rec.get("reason", "executed")),
            "features": rec.get("features") if isinstance(rec.get("features"), dict) else {},
        }

    def _age_weight(self, ts_str, now):
        try:
            ts = _parse_ts_local_naive(ts_str)
            age = max(0.0, (now - ts).total_seconds() / 86400.0)
        except Exception:
            age = 0.0
        return 0.5 ** (age / 90.0)

    def _persist(self):
        return save_json_atomic(self.experience_path, {
            "lessons": self.experience,
            "weights": self.weights,
            "bias": self.bias,
            "feature_stats": self.feature_stats,
            "feature_keys": self._feature_keys,
            "ticker_penalty": self.ticker_penalty,
        })

    def add_experience(self, record, auto_learn=True):
        norm = self._normalize(record)
        self.experience.append(norm)
        if auto_learn and len(self.experience) >= 20:
            self.learn_from_experience(persist=True)
        else:
            self._persist()
        return norm

    def log_lesson(self, ticker, predicted_prob, actual_outcome, error_magnitude=None, net=0.0, reason="executed", features=None):
        win = parse_win(actual_outcome)
        err = float(error_magnitude) if error_magnitude is not None else (float(predicted_prob) - (1.0 if win else 0.0))
        return self.add_experience({
            "ticker": ticker, "prob": float(predicted_prob), "win": win,
            "net": float(net), "error": err, "reason": reason, "features": features or {},
        })

    def get_ticker_penalty(self, ticker):
        return round(float(self.ticker_penalty.get(ticker, 0.0)), 4)

    def _standardize_feature(self, k, val):
        st = self.feature_stats.get(k)
        if not st:
            return float(val)
        sd = float(st.get("std", 1.0))
        mu = float(st.get("mean", 0.0))
        return (float(val) - mu) / sd if sd > 1e-8 else (float(val) - mu)

    def learn_from_experience(self, persist=True):
        if len(self.experience) < 20:
            return {"updated": False, "n": len(self.experience)}
        now = datetime.now()
        past = []
        for r in self.experience:
            try:
                ts = _parse_ts_local_naive(r["timestamp"])
                if ts <= now:
                    past.append(r)
            except Exception:
                past.append(r)
        if len(past) < 20:
            past = self.experience
        recent = past[-200:]
        brier_before = mean((r["prob"] - (1.0 if r["win"] else 0.0)) ** 2 for r in recent)
        total_w = 0.0
        weighted_err = 0.0
        for r in recent:
            w = self._age_weight(r["timestamp"], now)
            total_w += w
            weighted_err += w * (r["prob"] - (1.0 if r["win"] else 0.0))
        raw_offset = (weighted_err / total_w) if total_w else 0.0
        shrink = len(recent) / (len(recent) + 20.0)
        self.calibration_offset = float(max(-0.15, min(0.15, raw_offset * shrink)))

        all_tickers = set(self.BASE_PENALTIES.keys()) | set(self.ticker_penalty.keys()) | {r["ticker"] for r in recent}
        for ticker in all_tickers:
            if ticker == "UNKNOWN":
                continue
            base_pen = self.BASE_PENALTIES.get(ticker, 0.0)
            t = [r for r in recent if r["ticker"] == ticker]
            if len(t) >= 15:
                win_rate = mean(1.0 if r["win"] else 0.0 for r in t)
                gross_win = sum(r["net"] for r in t if r["win"])
                gross_loss = abs(sum(r["net"] for r in t if not r["win"]))
                pf = gross_win / (gross_loss + 1e-6) if gross_loss > 0 else (2.0 if gross_win > 0 else 1.0)
                if win_rate < 0.50 and pf < 1.0:
                    adj = min(0.05, (0.50 - win_rate) * 0.25)
                    self.ticker_penalty[ticker] = round(min(0.08, base_pen + adj), 4)
                elif win_rate > 0.60 and pf > 1.5:
                    adj = min(0.02, (win_rate - 0.60) * 0.15)
                    self.ticker_penalty[ticker] = round(max(-0.02, base_pen - adj), 4)
                else:
                    self.ticker_penalty[ticker] = round(base_pen, 4)
            else:
                self.ticker_penalty[ticker] = round(self.ticker_penalty.get(ticker, base_pen), 4)

        skipped = [r for r in recent if "skip" in r["reason"].lower()]
        if len(skipped) >= 20:
            skipped_win = mean(1.0 if r["win"] else 0.0 for r in skipped)
            if skipped_win > 0.55:
                self.min_prob = round(max(0.54, MIN_PROB - 0.01), 4)
            elif skipped_win < 0.40:
                self.min_prob = round(min(0.62, MIN_PROB + 0.01), 4)
            else:
                self.min_prob = float(MIN_PROB)

        valid = [r for r in recent[-100:] if r.get("features")]
        if len(valid) >= 20:
            if self._feature_keys is None:
                key_counts = {}
                for r in valid:
                    for k in r["features"]:
                        key_counts[k] = key_counts.get(k, 0) + 1
                self._feature_keys = sorted(k for k, cnt in key_counts.items() if cnt >= len(valid) * 0.8)
            if self._feature_keys:
                stats = {}
                for k in self._feature_keys:
                    vals = [float(r["features"][k]) for r in valid if k in r["features"]]
                    stats[k] = {"mean": round(mean(vals), 6), "std": round(max(1e-6, stdev(vals)), 6)}
                self.feature_stats = stats

                w_tmp = {k: 0.0 for k in self._feature_keys}
                b_tmp = 0.0
                for _epoch in range(5):
                    for r in valid:
                        feats = r["features"]
                        if not set(self._feature_keys).issubset(feats.keys()):
                            continue
                        z = b_tmp + sum(w_tmp[k] * self._standardize_feature(k, feats[k]) for k in self._feature_keys)
                        z = max(-30.0, min(30.0, z))
                        p = 1.0 / (1.0 + math.exp(-z))
                        y = 1.0 if r["win"] else 0.0
                        grad = p - y
                        w_age = self._age_weight(r["timestamp"], now)
                        eff_lr = 0.05 * w_age
                        b_tmp -= eff_lr * grad
                        for k in self._feature_keys:
                            old = w_tmp[k]
                            xk = self._standardize_feature(k, feats[k])
                            w_tmp[k] = old - eff_lr * (grad * xk + 0.01 * old)
                self.weights = {k: round(v, 6) for k, v in w_tmp.items()}
                self.bias = round(b_tmp, 6)

        saved = self._persist() if persist else False
        brier_after = mean(
            (clamp_prob(r["prob"] - self.calibration_offset - self.ticker_penalty.get(r["ticker"], 0.0)) - (1.0 if r["win"] else 0.0)) ** 2
            for r in recent
        )
        return {
            "updated": True, "saved": saved, "n": len(self.experience),
            "calibration_offset": round(self.calibration_offset, 4),
            "min_prob": round(self.min_prob, 4),
            "penalties": dict(self.ticker_penalty),
            "brier_before": round(brier_before, 4),
            "brier_after": round(brier_after, 4),
            "weights": dict(self.weights),
        }

    def predict_prob(self, ticker, features=None, fallback_raw_prob=0.57):
        raw = float(fallback_raw_prob)
        if isinstance(features, dict) and self._feature_keys and set(features.keys()) >= set(self._feature_keys) and self.weights:
            z = self.bias + sum(
                self.weights.get(k, 0.0) * self._standardize_feature(k, features[k])
                for k in self._feature_keys
            )
            z = max(-30.0, min(30.0, z))
            raw = 1.0 / (1.0 + math.exp(-z))
        cal = raw - self.calibration_offset - self.ticker_penalty.get(ticker, 0.0)
        return round(clamp_prob(cal), 4)


# ================= SPORTS: ELO =================
class Elo:
    def __init__(self, base=1500.0, k=20.0, home_adv=65.0):
        self.ratings = {}
        self.base = base
        self.k = k
        self.home_adv = home_adv

    def set_rating(self, team, rating):
        self.ratings[team] = float(rating)

    def rating(self, team):
        return self.ratings.get(team, self.base)

    def expected(self, home, away, include_home_adv=True):
        rh = self.rating(home) + (self.home_adv if include_home_adv else 0.0)
        ra = self.rating(away)
        return 1.0 / (1.0 + 10 ** ((ra - rh) / 400.0))

    def edge(self, home, away, include_home_adv=False):
        return self.expected(home, away, include_home_adv=include_home_adv) - 0.5

    def update(self, home, away, home_goals, away_goals):
        rh = self.rating(home)
        ra = self.rating(away)
        exp_h = self.expected(home, away, include_home_adv=True)
        score_h = 1.0 if home_goals > away_goals else (0.5 if home_goals == away_goals else 0.0)
        gd = abs(home_goals - away_goals)
        k_eff = self.k * min(1.5, 1.0 + gd * 0.10)
        self.ratings[home] = rh + k_eff * (score_h - exp_h)
        self.ratings[away] = ra + k_eff * ((1.0 - score_h) - (1.0 - exp_h))


def elo_learn(elo_dict, results, k=20.0, path="elo.json"):
    elo = dict(elo_dict)
    for home, away, res in results:
        eh = elo.get(home, 1500.0)
        ea = elo.get(away, 1500.0)
        exp_h = 1.0 / (1.0 + 10.0 ** (-(eh - ea) / 400.0))
        elo[home] = round(eh + k * (res - exp_h), 1)
        elo[away] = round(ea + k * ((1 - res) - (1 - exp_h)), 1)
    save_json_atomic(path, elo)
    return elo


def elo_from_file(path="elo.json", default=None):
    return load_json(path, default or {})


# ================= SPORTS: TEAM NORMALIZATION & FUZZY MATCHING =================
TEAM_ALIASES = {
    "man utd": "manchester united", "man united": "manchester united",
    "man city": "manchester city",
    "spurs": "tottenham", "tottenham hotspur": "tottenham",
    "wolves": "wolverhampton wanderers", "wolverhampton": "wolverhampton wanderers",
    "newcastle": "newcastle united", "west ham": "west ham united",
    "nottm forest": "nottingham forest", "nott m forest": "nottingham forest",
    "brighton": "brighton", "brighton hove albion": "brighton",
    "leicester": "leicester", "leeds": "leeds",
    "sheffield utd": "sheffield united",
    "inter": "inter", "inter milan": "inter", "internazionale": "inter",
    "ac milan": "ac milan", "milan": "ac milan",
    "as roma": "roma", "hellas verona": "verona",
    "atletico madrid": "atletico madrid", "atletico": "atletico madrid",
    "ath bilbao": "athletic club", "athletic bilbao": "athletic club",
    "real sociedad": "real sociedad", "real betis": "real betis",
    "bayern": "bayern munich", "bayern munchen": "bayern munich", "fc bayern munchen": "bayern munich",
    "dortmund": "borussia dortmund",
    "rb leipzig": "rasenballsport leipzig", "leipzig": "rasenballsport leipzig",
    "leverkusen": "bayer leverkusen",
    "m gladbach": "borussia m gladbach", "monchengladbach": "borussia m gladbach", "borussia monchengladbach": "borussia m gladbach",
    "psg": "paris saint germain", "paris sg": "paris saint germain",
    "st etienne": "saint etienne", "saint etienne": "saint etienne",
    "lyon": "lyon", "olympique lyonnais": "lyon",
    "marseille": "marseille", "olympique de marseille": "marseille",
    "fc copenhagen": "kobenhavn", "copenhagen": "kobenhavn", "fc kobenhavn": "kobenhavn",
}

_CLUB_AFFIXES = {
    "fc", "afc", "cf", "sc", "ac", "as", "fk", "bk", "ik", "if", "sk", "nk",
    "cd", "ud", "rcd", "sd", "ssc", "us", "uc", "vfb", "vfl", "fsv", "tsv", "bsc",
}


def _norm_team(name):
    s = re.sub(r"[^a-z0-9\s]", " ", str(name or "").lower()).strip()
    s = re.sub(r"\s+", " ", s)
    if s in TEAM_ALIASES:
        return TEAM_ALIASES[s]
    tokens = s.split()
    if len(tokens) > 1:
        stripped = [t for t in tokens if t not in _CLUB_AFFIXES]
        if stripped:
            s2 = " ".join(stripped)
            return TEAM_ALIASES.get(s2, s2)
    return s


def _fuzzy_lookup(norm_name, table):
    if not norm_name or not table:
        return None
    if norm_name in table:
        return table[norm_name]
    tokens = set(norm_name.split())
    best_key = None
    best_score = 0.0
    for k in table:
        kt = set(k.split())
        if not kt:
            continue
        inter = len(tokens & kt)
        if inter > 0:
            score = inter / max(len(tokens), len(kt))
            if score > best_score and score >= 0.5:
                best_score = score
                best_key = k
    return table[best_key] if best_key else None


# ================= SPORTS: v4.7.1 RULES + TRIPLE-LOCK =================
RULE_TO_CANONICAL = {
    "Rule4 home attack >=2.5": "Rule4_home_attack",
    "Rule1 derby": "Rule1_derby",
    "Rule7 away upset": "Rule7_away_upset",
    "Rule2-FIXED": "Rule2_FIXED",
    "Rule2-TRAP grind wins": "Rule2_TRAP",
    "Rule3 low goals": "Rule3_low_goals",
    "Rule5 away attack": "Rule5_away_attack",
    "Default home": "Default_home",
}


def v471_predict(home_wins_last3, home_goals_home, away_goals_away,
                 is_derby, league_avg_goals, points_gap):
    """v4.7.1 deterministic heuristic rules. Returns (pick, conf_label, rule_desc)."""
    if home_goals_home >= 2.5:
        return ("1", "HIGH", "Rule4 home attack >=2.5")
    if is_derby and points_gap <= 8:
        return ("X", "HIGH", "Rule1 derby")
    if away_goals_away >= 2.0 and home_goals_home < 1.2:
        return ("X", "LOW", "Rule7 away upset")
    if home_wins_last3 >= 2 and home_goals_home >= 1.5:
        return ("1", "HIGH", "Rule2-FIXED")
    if home_wins_last3 >= 2 and home_goals_home < 1.5:
        return ("X", "LOW", "Rule2-TRAP grind wins")
    if league_avg_goals < 2.4:
        return ("X", "MEDIUM", "Rule3 low goals")
    if away_goals_away >= 2.5:
        return ("2", "MEDIUM", "Rule5 away attack")
    return ("1", "MEDIUM", "Default home")


def infer_v471_rule(feats, hx_adj, ax_adj):
    """Map match features / xG values to a canonical v4.7.x rule key."""
    hw3 = float(feats.get("home_wins_last3", 1 if hx_adj >= 1.55 and ax_adj < 1.35 else 0) or 0)
    hg_h = float(feats.get("home_goals_home", hx_adj) or hx_adj)
    ag_a = float(feats.get("away_goals_away", ax_adj) or ax_adj)
    is_derby = bool(feats.get("is_derby", False))
    l_avg = float(feats.get("avg_goals", hx_adj + ax_adj) or 2.5)
    pt_gap = abs(float(feats.get("pos_diff", feats.get("points_gap", 5)) or 5))
    _, _, desc = v471_predict(hw3, hg_h, ag_a, is_derby, l_avg, pt_gap)
    return RULE_TO_CANONICAL.get(desc, "Default_home")


def triple_lock_vote(fotmob, sofascore, flashscore, veto=False):
    votes = {"1": 0, "X": 0, "2": 0}
    for v in (fotmob, sofascore, flashscore):
        if v in votes:
            votes[v] += 1
    if max(votes.values()) == 3:
        pick, conf = max(votes, key=votes.get), "HIGH"
    elif max(votes.values()) == 2:
        pick, conf = max(votes, key=votes.get), "MEDIUM"
    else:
        pick, conf = "X", "LOW"
    if veto and conf == "HIGH":
        conf = "MEDIUM"
    elif veto and conf == "MEDIUM":
        conf = "LOW"
    return pick, conf


def apply_triple_lock(pick, info, feats):
    if all(feats.get(k) for k in ("fotmob_pick", "sofascore_pick", "flashscore_pick")):
        tl_pick, tl_conf = triple_lock_vote(
            feats["fotmob_pick"],
            feats["sofascore_pick"],
            feats["flashscore_pick"],
            veto=bool(feats.get("flashscore_xi_veto", False)),
        )
        info["triple_lock_pick"] = tl_pick
        info["triple_lock_conf"] = tl_conf
        if tl_conf == "HIGH" or info.get("score_margin", 1.0) < 0.03:
            if tl_pick != pick:
                info["second"] = pick
                pick = tl_pick
                info["pick"] = tl_pick
            conf_floor = {"HIGH": 0.65, "MEDIUM": 0.55, "LOW": 0.45}[tl_conf]
            cur_conf = float(info.get("confidence", conf_floor))
            info["confidence"] = round(
                max(cur_conf, conf_floor) if tl_conf == "HIGH" else min(cur_conf, conf_floor + 0.04),
                4,
            )
            info["reason"] = (info.get("reason", "") + f" | TripleLock {tl_pick} {tl_conf}").strip(" |")
    return pick, info


# ================= SPORTS: RECENCY FORM & AUTO FORM PULL =================
class RecencyForm:
    def __init__(self, results):
        self.results = {_norm_team(k): v for k, v in (results or {}).items()}

    def _decay(self, date_str, ref):
        try:
            d = datetime.fromisoformat(str(date_str)).date()
            age = max(0, (ref - d).days)
        except Exception:
            age = 0
        return 0.5 ** (age / 30.0)

    def _get_rows(self, team):
        nt = _norm_team(team)
        rows = self.results.get(nt)
        if rows is None:
            rows = _fuzzy_lookup(nt, self.results)
        return rows or []

    def form_60_40(self, team, ref=None):
        ref = ref or date.today()
        rows = self._get_rows(team)
        if not rows:
            return 0.5
        total_w = 0.0
        total = 0.0
        for ds, res in rows:
            w = self._decay(ds, ref)
            pts = 1.0 if res == "W" else (0.5 if res == "D" else 0.0)
            total_w += w * pts
            total += w
        return (total_w / total) if total else 0.5

    def momentum(self, team, ref=None):
        rows = self._get_rows(team)
        if len(rows) < 4:
            return 0.0

        def avg(sub):
            vals = [1.0 if r == "W" else (0.5 if r == "D" else 0.0) for _, r in sub]
            return sum(vals) / len(vals) if vals else 0.5

        return avg(rows[-3:]) - avg(rows[-10:-3])


# ================= SPORTS: DIXON-COLES + DRAW FLOOR =================
class XGModelDixonColes:
    def __init__(self, rho=-0.13, home_boost=1.12, max_goals=7):
        self.rho = rho
        self.home_boost = home_boost
        self.max_goals = max_goals

    def dixon_coles_correction(self, hg, ag, hx, ax):
        if hg == 0 and ag == 0:
            v = 1 - (self.rho * hx * ax)
        elif hg == 0 and ag == 1:
            v = 1 + (self.rho * hx)
        elif hg == 1 and ag == 0:
            v = 1 + (self.rho * ax)
        elif hg == 1 and ag == 1:
            v = 1 - self.rho
        else:
            v = 1.0
        return max(0.01, v)

    def league_draw_mult(self, league):
        return LEAGUE_DRAW_MULT.get(league, 1.06)

    def probs(self, hx, ax, league="EPL", is_home=True, draw_floor=None):
        mult = LEAGUE_HOME_ADV.get(league, self.home_boost) if is_home else 1.0
        hx_adj = max(0.05, hx * mult)
        ax_adj = max(0.05, ax)
        ph = px = pa = 0.0
        for hg in range(self.max_goals + 1):
            for ag in range(self.max_goals + 1):
                p = poisson(hx_adj, hg) * poisson(ax_adj, ag) * self.dixon_coles_correction(hg, ag, hx_adj, ax_adj)
                if hg > ag:
                    ph += p
                elif hg == ag:
                    px += p
                else:
                    pa += p
        px *= self.league_draw_mult(league)
        total = ph + px + pa
        if total <= 0:
            return (0.33, 0.34, 0.33)
        ph, px, pa = ph / total, px / total, pa / total

        floor = float(draw_floor) if draw_floor is not None else LEAGUE_DRAW_FLOOR.get(league, 0.28)
        if px < floor and (ph + pa) > 0:
            rem = 1.0 - floor
            scale = rem / (ph + pa)
            ph *= scale
            pa *= scale
            px = floor
        return (ph, px, pa)

    def xpoints(self, hx, ax, league="EPL", is_home=True):
        p1, px, p2 = self.probs(hx, ax, league, is_home)
        return 3 * p1 + px, 3 * p2 + px


# ================= SPORTS: 6-SOURCE AUTO PULL HX / AX + DIAGNOSTICS =================
UNDERSTAT_LEAGUES = {
    "EPL": "EPL", "ENG": "EPL", "Premier League": "EPL",
    "La Liga": "La_liga", "LaLiga": "La_liga", "ESP": "La_liga",
    "Bundesliga": "Bundesliga", "GER": "Bundesliga",
    "Serie A": "Serie_A", "SerieA": "Serie_A", "ITA": "Serie_A",
    "Ligue 1": "Ligue_1", "Ligue1": "Ligue_1", "FRA": "Ligue_1",
}

FBREF_LEAGUES = {
    "EPL": ("EPL", "https://fbref.com/en/comps/9/Premier-League-Stats"),
    "ENG": ("EPL", "https://fbref.com/en/comps/9/Premier-League-Stats"),
    "Premier League": ("EPL", "https://fbref.com/en/comps/9/Premier-League-Stats"),
    "LaLiga": ("LaLiga", "https://fbref.com/en/comps/12/La-Liga-Stats"),
    "La Liga": ("LaLiga", "https://fbref.com/en/comps/12/La-Liga-Stats"),
    "ESP": ("LaLiga", "https://fbref.com/en/comps/12/La-Liga-Stats"),
    "SerieA": ("SerieA", "https://fbref.com/en/comps/11/Serie-A-Stats"),
    "Serie A": ("SerieA", "https://fbref.com/en/comps/11/Serie-A-Stats"),
    "ITA": ("SerieA", "https://fbref.com/en/comps/11/Serie-A-Stats"),
    "Bundesliga": ("Bundesliga", "https://fbref.com/en/comps/20/Bundesliga-Stats"),
    "GER": ("Bundesliga", "https://fbref.com/en/comps/20/Bundesliga-Stats"),
    "Ligue1": ("Ligue1", "https://fbref.com/en/comps/13/Ligue-1-Stats"),
    "Ligue 1": ("Ligue1", "https://fbref.com/en/comps/13/Ligue-1-Stats"),
    "FRA": ("Ligue1", "https://fbref.com/en/comps/13/Ligue-1-Stats"),
    "Championship": ("Championship", "https://fbref.com/en/comps/10/Championship-Stats"),
    "ENG2": ("Championship", "https://fbref.com/en/comps/10/Championship-Stats"),
}

ESPN_LEAGUES = {
    "EPL": "eng.1", "ENG": "eng.1", "Premier League": "eng.1",
    "Championship": "eng.2", "ENG2": "eng.2",
    "La Liga": "esp.1", "LaLiga": "esp.1", "ESP": "esp.1",
    "Bundesliga": "ger.1", "GER": "ger.1",
    "Serie A": "ita.1", "SerieA": "ita.1", "ITA": "ita.1",
    "Ligue 1": "fra.1", "Ligue1": "fra.1", "FRA": "fra.1",
    "Eredivisie": "ned.1", "NED": "ned.1",
    "Primeira Liga": "por.1",
    "Superliga": "den.1", "DEN": "den.1",
    "Allsvenskan": "swe.1", "SWE": "swe.1",
    "Eliteserien": "nor.1", "NOR": "nor.1",
    "Super League": "gre.1", "GRE": "gre.1",
    "UCL": "uefa.champions",
    "UEL": "uefa.europa",
}

OPENFOOTBALL_LEAGUES = {
    "EPL": "en.1", "ENG": "en.1", "Premier League": "en.1",
    "Championship": "en.2", "ENG2": "en.2",
    "La Liga": "es.1", "LaLiga": "es.1", "ESP": "es.1",
    "Bundesliga": "de.1", "GER": "de.1",
    "Serie A": "it.1", "SerieA": "it.1", "ITA": "it.1",
    "Ligue 1": "fr.1", "Ligue1": "fr.1", "FRA": "fr.1",
}


class AutoXGProvider:
    def __init__(self, cache_path="xg_cache.json", ttl_hours=12, timeout=7, season=None, blend_sources=True, allow_network=True):
        self.cache_path = cache_path
        self.ttl_seconds = ttl_hours * 3600
        self.timeout = timeout
        self.blend_sources = blend_sources
        self.allow_network = bool(allow_network)
        now = datetime.now()
        self.season = season or (now.year if now.month >= 7 else now.year - 1)
        self.cache = load_json(cache_path, {})
        self.fetch_errors = {}

    def _get_cached(self, key):
        entry = self.cache.get(key)
        if not isinstance(entry, dict):
            return None
        ts = entry.get("ts", 0)
        if (datetime.now().timestamp() - float(ts)) > self.ttl_seconds:
            return None
        return entry.get("data")

    def _set_cached(self, key, data):
        self.cache[key] = {"ts": datetime.now().timestamp(), "data": data}
        save_json_atomic(self.cache_path, self.cache)

    def _fetch_text(self, url):
        if not self.allow_network:
            raise RuntimeError("Network fetching disabled")
        with _urlopen_resilient(url, timeout=self.timeout) as resp:
            return resp.read().decode("utf-8", errors="replace")

    def fetch_understat_league(self, league="EPL"):
        slug = UNDERSTAT_LEAGUES.get(league)
        if not slug:
            return {}
        cache_key = f"understat:{slug}:{self.season}"
        cached = self._get_cached(cache_key)
        if cached:
            return cached
        url = f"https://understat.com/league/{slug}/{self.season}"
        try:
            raw_html = self._fetch_text(url)
            m = re.search(r"teamsData\s*=\s*JSON\.parse\('([^']+)'\)", raw_html)
            if not m:
                self.fetch_errors[cache_key] = "teamsData JSON not found in HTML"
                return {}
            decoded = re.sub(r"\\x([0-9a-fA-F]{2})", lambda h: chr(int(h.group(1), 16)), m.group(1))
            teams_raw = json.loads(decoded)
            stats = {}
            league_xg_tot = 0.0
            league_m_tot = 0
            for _tid, tinfo in teams_raw.items():
                title = _norm_team(tinfo.get("title", ""))
                hist = tinfo.get("history", []) or []
                if not title or not hist:
                    continue
                n = len(hist)
                xg_for = sum(float(x.get("xG", 0.0)) for x in hist)
                xg_ag = sum(float(x.get("xGA", 0.0)) for x in hist)
                xpts_tot = sum(float(x.get("xpts", 0.0)) for x in hist)
                rec = hist[-6:]
                s_xg_for = 0.65 * mean(float(x.get("xG", 0.0)) for x in rec) + 0.35 * (xg_for / n)
                s_xg_ag = 0.65 * mean(float(x.get("xGA", 0.0)) for x in rec) + 0.35 * (xg_ag / n)
                stats[title] = {
                    "xg_for": round(s_xg_for, 4),
                    "xg_ag": round(s_xg_ag, 4),
                    "npxG_per_game": round(s_xg_for, 4),
                    "npxGA_per_game": round(s_xg_ag, 4),
                    "xPTS": round(xpts_tot, 2),
                    "matches": n,
                }
                league_xg_tot += xg_for
                league_m_tot += n
            league_avg = (league_xg_tot / league_m_tot) if league_m_tot > 0 else 1.35
            out = {"league_avg": round(league_avg, 4), "teams": stats}
            self._set_cached(cache_key, out)
            self.fetch_errors.pop(cache_key, None)
            return out
        except Exception as exc:
            self.fetch_errors[cache_key] = f"{type(exc).__name__}: {exc}"
            return {}

    def _from_understat(self, nh, na, league):
        ust = self.fetch_understat_league(league)
        teams = ust.get("teams", {}) if ust else {}
        ht = _fuzzy_lookup(nh, teams)
        at = _fuzzy_lookup(na, teams)
        if not ht or not at:
            return None
        l_avg = max(0.8, float(ust.get("league_avg", 1.35)))
        hx = max(0.25, min(4.0, (ht["xg_for"] / l_avg) * (at["xg_ag"] / l_avg) * l_avg))
        ax = max(0.20, min(3.8, (at["xg_for"] / l_avg) * (ht["xg_ag"] / l_avg) * l_avg))
        return round(hx, 3), round(ax, 3), 0.25

    @staticmethod
    def _flatten_cols(df):
        cols = []
        for col in df.columns:
            if isinstance(col, tuple):
                parts = [str(c) for c in col if "Unnamed" not in str(c)]
                cols.append("_".join(parts).strip("_"))
            else:
                cols.append(str(col).strip())
        return cols

    def parse_fbref_html(self, html, cache_key="fbref"):
        clean_html = html.replace("<!--", "").replace("-->", "")
        out = {}
        if pd is None:
            self.fetch_errors[cache_key] = "pandas not installed for FBref HTML parsing"
            return {}
        try:
            tables_for = pd.read_html(io.StringIO(clean_html), attrs={"id": "stats_squads_shooting_for"})
            if not tables_for:
                self.fetch_errors[cache_key] = "stats_squads_shooting_for not found"
                return {}
            df = tables_for[0]
            df.columns = self._flatten_cols(df)
            squad_col = next((c for c in df.columns if "Squad" in c), None)
            xg_col = next((c for c in df.columns if c.strip() == "xG" or c.endswith("_xG")), None)
            xga_col = next((c for c in df.columns if "xGA" in c), None)
            mp_col = next((c for c in df.columns if c == "MP" or c.endswith("_MP") or "90s" in c), None)
            if not squad_col or not xg_col:
                self.fetch_errors[cache_key] = "Required columns missing in FBref table"
                return {}

            xga_map = {}
            if not xga_col:
                try:
                    tables_ag = pd.read_html(io.StringIO(clean_html), attrs={"id": "stats_squads_shooting_against"})
                    if tables_ag:
                        df_ag = tables_ag[0]
                        df_ag.columns = self._flatten_cols(df_ag)
                        sq_a = next((c for c in df_ag.columns if "Squad" in c), None)
                        xg_a = next((c for c in df_ag.columns if c.strip() == "xG" or c.endswith("_xG")), None)
                        mp_a = next((c for c in df_ag.columns if c == "MP" or c.endswith("_MP") or "90s" in c), None)
                        if sq_a and xg_a:
                            for _, r_ag in df_ag.iterrows():
                                sq_name = re.sub(r"^vs\s+", "", str(r_ag[sq_a]).strip(), flags=re.I)
                                if not sq_name or sq_name == "Squad":
                                    continue
                                try:
                                    xga_val = float(r_ag[xg_a])
                                    mp_val = max(1.0, float(r_ag[mp_a])) if mp_a else 1.0
                                    xga_map[_norm_team(sq_name)] = xga_val / mp_val
                                except Exception:
                                    continue
                except Exception:
                    pass

            for _, row in df.iterrows():
                team = str(row[squad_col]).strip()
                if not team or team == "Squad":
                    continue
                try:
                    xg = float(row[xg_col])
                    mp = float(row[mp_col]) if mp_col else 1.0
                    if mp <= 0:
                        mp = 1.0
                    xg_pg = xg / mp
                    nt = _norm_team(team)
                    if xga_col:
                        xga_pg = float(row[xga_col]) / mp
                    elif nt in xga_map:
                        xga_pg = xga_map[nt]
                    else:
                        xga_pg = xg_pg
                except Exception:
                    continue
                out[nt] = {
                    "hx": round(xg_pg * 1.15, 3),
                    "ax": round(xg_pg * 0.90, 3),
                    "hxga": round(xga_pg * 0.90, 3),
                    "axga": round(xga_pg * 1.15, 3),
                    "xg_pg": round(xg_pg, 4),
                    "xga_pg": round(xga_pg, 4),
                }
        except Exception as exc:
            self.fetch_errors[cache_key] = f"{type(exc).__name__}: {exc}"
            return {}
        return out

    def fetch_fbref_league(self, league="EPL"):
        spec = FBREF_LEAGUES.get(league)
        if not spec:
            return {}
        canon, url = spec
        cache_key = f"fbref:{canon}:{self.season}"
        cached = self._get_cached(cache_key)
        if cached:
            return cached
        try:
            html = self._fetch_text(url)
        except Exception as exc:
            self.fetch_errors[cache_key] = f"{type(exc).__name__}: {exc}"
            return {}
        out = self.parse_fbref_html(html, cache_key=cache_key)
        if out:
            self._set_cached(cache_key, out)
            self.fetch_errors.pop(cache_key, None)
        return out

    def _from_fbref(self, nh, na, league):
        data = self.fetch_fbref_league(league)
        if not data:
            return None
        ht = _fuzzy_lookup(nh, data)
        at = _fuzzy_lookup(na, data)
        if not ht or not at:
            return None
        if "xg_pg" in ht and "xga_pg" in at:
            l_avg = max(0.8, mean(v.get("xg_pg", 1.35) for v in data.values()))
            hx = max(0.25, min(4.0, (ht["xg_pg"] / l_avg) * (at["xga_pg"] / l_avg) * l_avg))
            ax = max(0.20, min(3.8, (at["xg_pg"] / l_avg) * (ht["xga_pg"] / l_avg) * l_avg))
            return round(hx, 3), round(ax, 3), 0.20
        return round(float(ht["hx"]), 3), round(float(at["ax"]), 3), 0.20

    def fetch_espn_standings(self, league="EPL"):
        slug = ESPN_LEAGUES.get(league)
        if not slug:
            return {}
        cache_key = f"espn:{slug}:{self.season}"
        cached = self._get_cached(cache_key)
        if cached:
            return cached
        url = f"https://site.api.espn.com/apis/v2/sports/soccer/{slug}/standings?season={self.season}"
        try:
            payload = json.loads(self._fetch_text(url))
            entries = []
            for child in payload.get("children", []):
                entries.extend(child.get("standings", {}).get("entries", []))
            if not entries:
                entries = payload.get("standings", {}).get("entries", [])
            stats = {}
            tot_gf = 0.0
            tot_gp = 0.0
            for ent in entries:
                t_obj = ent.get("team", {})
                name = _norm_team(t_obj.get("displayName") or t_obj.get("name", ""))
                smap = {s.get("name"): float(s.get("value", 0.0)) for s in ent.get("stats", []) if s.get("value") is not None}
                gp = max(1.0, smap.get("gamesPlayed", 0.0))
                gf = smap.get("pointsFor", smap.get("goalsFor", 0.0))
                ga = smap.get("pointsAgainst", smap.get("goalsAgainst", 0.0))
                if name and gp >= 1.0 and (gf > 0 or ga > 0):
                    stats[name] = {"gf_pg": round(gf / gp, 4), "ga_pg": round(ga / gp, 4), "gp": int(gp)}
                    tot_gf += gf
                    tot_gp += gp
            l_avg = (tot_gf / tot_gp) if tot_gp > 0 else 1.35
            out = {"league_avg": round(l_avg, 4), "teams": stats}
            if stats:
                self._set_cached(cache_key, out)
                self.fetch_errors.pop(cache_key, None)
            else:
                self.fetch_errors[cache_key] = "Empty standings entries"
            return out
        except Exception as exc:
            self.fetch_errors[cache_key] = f"{type(exc).__name__}: {exc}"
            return {}

    def _from_espn(self, nh, na, league):
        data = self.fetch_espn_standings(league)
        teams = data.get("teams", {}) if data else {}
        ht = _fuzzy_lookup(nh, teams)
        at = _fuzzy_lookup(na, teams)
        if not ht or not at:
            return None
        l_avg = max(0.8, float(data.get("league_avg", 1.35)))
        hx = max(0.25, min(4.0, (ht["gf_pg"] / l_avg) * (at["ga_pg"] / l_avg) * l_avg))
        ax = max(0.20, min(3.8, (at["gf_pg"] / l_avg) * (ht["ga_pg"] / l_avg) * l_avg))
        return round(hx, 3), round(ax, 3), 0.15

    def fetch_openfootball_league(self, league="EPL"):
        code = OPENFOOTBALL_LEAGUES.get(league)
        if not code:
            return []
        yr2 = str(self.season + 1)[-2:]
        season_slug = f"{self.season}-{yr2}"
        cache_key = f"openfootball:{code}:{season_slug}"
        cached = self._get_cached(cache_key)
        if cached:
            return cached
        last_exc = None
        for slug_try in (season_slug, str(self.season)):
            url = f"https://raw.githubusercontent.com/openfootball/football.json/master/{slug_try}/{code}.json"
            try:
                payload = json.loads(self._fetch_text(url))
                matches = []
                for m in payload.get("matches", []):
                    sc = (m.get("score") or {}).get("ft")
                    if isinstance(sc, list) and len(sc) == 2:
                        matches.append({
                            "home": m.get("team1", ""),
                            "away": m.get("team2", ""),
                            "home_goals": float(sc[0]),
                            "away_goals": float(sc[1]),
                        })
                if matches:
                    self._set_cached(cache_key, matches)
                    self.fetch_errors.pop(cache_key, None)
                    return matches
                last_exc = "No completed matches in JSON"
            except Exception as exc:
                last_exc = f"{type(exc).__name__}: {exc}"
        if last_exc:
            self.fetch_errors[cache_key] = last_exc
        return []

    def _from_openfootball(self, nh, na, league):
        matches = self.fetch_openfootball_league(league)
        if not matches:
            return None
        return self._from_match_rows(nh, na, matches, weight=0.15)

    @staticmethod
    def _team_matches(target_norm, candidate_norm):
        if not target_norm or not candidate_norm:
            return False
        if target_norm == candidate_norm:
            return True
        t_tok = set(target_norm.split())
        c_tok = set(candidate_norm.split())
        inter = len(t_tok & c_tok)
        return inter > 0 and (inter / max(len(t_tok), len(c_tok))) >= 0.5

    @classmethod
    def _from_match_rows(cls, nh, na, rows, weight=0.10):
        h_for, h_ag, a_for, a_ag = [], [], [], []
        all_hg, all_ag = [], []
        for m in rows[-400:]:
            mh = _norm_team(m.get("home", ""))
            ma = _norm_team(m.get("away", ""))
            hg = float(m.get("home_xg", m.get("home_goals", 1.35)))
            ag = float(m.get("away_xg", m.get("away_goals", 1.15)))
            all_hg.append(hg)
            all_ag.append(ag)
            if cls._team_matches(nh, mh):
                h_for.append(hg)
                h_ag.append(ag)
            if cls._team_matches(na, ma):
                a_for.append(ag)
                a_ag.append(hg)
        if not h_for or not a_for:
            return None
        avg_h = max(0.8, mean(all_hg)) if all_hg else 1.45
        avg_a = max(0.7, mean(all_ag)) if all_ag else 1.15
        hx = ((mean(h_for[-10:]) / avg_h) * (mean(a_ag[-10:]) / avg_h)) * avg_h
        ax = ((mean(a_for[-10:]) / avg_a) * (mean(h_ag[-10:]) / avg_a)) * avg_a
        return round(max(0.25, min(4.0, hx)), 3), round(max(0.20, min(3.8, ax)), 3), weight

    @staticmethod
    def implied_xg_from_odds(odds, home_adv=1.10):
        try:
            o1, ox, o2 = float(odds["1"]), float(odds["X"]), float(odds["2"])
            if o1 <= 1.01 or ox <= 1.01 or o2 <= 1.01:
                return None
            inv1, invx, inv2 = 1.0 / o1, 1.0 / ox, 1.0 / o2
            s = inv1 + invx + inv2
            t1, tx, t2 = inv1 / s, invx / s, inv2 / s
        except Exception:
            return None

        def eval_pair(hx_eff, ax_eff):
            ph = px = pa = 0.0
            for hg in range(7):
                ph_g = poisson(hx_eff, hg)
                for ag in range(7):
                    p = ph_g * poisson(ax_eff, ag)
                    if hg > ag:
                        ph += p
                    elif hg == ag:
                        px += p
                    else:
                        pa += p
            tot = ph + px + pa or 1.0
            ph, px, pa = ph / tot, px / tot, pa / tot
            return (ph - t1) ** 2 + 1.5 * (px - tx) ** 2 + (pa - t2) ** 2

        best_err = 1e9
        best_hx, best_ax = 1.35, 1.15
        for i in range(3, 25):
            hx = i * 0.15
            for j in range(3, 23):
                ax = j * 0.15
                err = eval_pair(hx, ax)
                if err < best_err:
                    best_err = err
                    best_hx, best_ax = hx, ax

        c_hx, c_ax = best_hx, best_ax
        for di in range(-8, 9):
            hx = max(0.20, c_hx + di * 0.02)
            for dj in range(-8, 9):
                ax = max(0.20, c_ax + dj * 0.02)
                err = eval_pair(hx, ax)
                if err < best_err:
                    best_err = err
                    best_hx, best_ax = hx, ax

        neutral_hx = max(0.20, best_hx / max(1.0, home_adv))
        return round(neutral_hx, 3), round(best_ax, 3), 0.10

    def pull_hx_ax(self, game, feats=None, match_history=None, return_breakdown=False, force_refresh=False):
        feats = feats or {}
        has_manual = feats.get("hx") is not None and feats.get("ax") is not None
        is_real = bool(feats.get("real", game.get("real", False)))
        has_flashscore = feats.get("flashscore_hx") is not None and feats.get("flashscore_ax") is not None

        if has_manual and is_real and not force_refresh and not has_flashscore:
            hx, ax = float(feats["hx"]), float(feats["ax"])
            src = feats.get("xg_source", "verified_feats")
            hadj = bool(feats.get("home_adjusted", False))
            if return_breakdown:
                return hx, ax, src, hadj, {src: {"hx": hx, "ax": ax, "weight": 1.0}}
            return hx, ax, src, hadj

        home = game.get("home", "")
        away = game.get("away", "")
        league = feats.get("league_hint") or game.get("league", "EPL")
        nh = _norm_team(home)
        na = _norm_team(away)
        h_adv = LEAGUE_HOME_ADV.get(league, 1.12)

        found = []
        breakdown = {}

        if has_manual and is_real and not force_refresh:
            hx, ax = float(feats["hx"]), float(feats["ax"])
            src = feats.get("xg_source", "verified_feats")
            found.append((src, hx, ax, 0.80))
            breakdown[src] = {"hx": hx, "ax": ax, "weight": 0.80}
        else:
            for name, res in (
                ("understat", self._from_understat(nh, na, league)),
                ("fbref", self._from_fbref(nh, na, league)),
                ("espn", self._from_espn(nh, na, league)),
                ("openfootball", self._from_openfootball(nh, na, league)),
                ("history", self._from_match_rows(nh, na, match_history, weight=0.10) if match_history else None),
                ("odds_implied", self.implied_xg_from_odds(game.get("odds", {}) or {}, home_adv=h_adv)),
            ):
                if res:
                    found.append((name, res[0], res[1], res[2]))
                    breakdown[name] = {"hx": res[0], "ax": res[1], "weight": res[2]}

            if feats.get("fbref_hx") is not None and feats.get("fbref_ax") is not None and "fbref" not in breakdown:
                fb_hx, fb_ax = float(feats["fbref_hx"]), float(feats["fbref_ax"])
                found.append(("fbref_manual", fb_hx, fb_ax, 0.20))
                breakdown["fbref_manual"] = {"hx": fb_hx, "ax": fb_ax, "weight": 0.20}

            if has_manual:
                mhx, max_v = float(feats["hx"]), float(feats["ax"])
                found.append(("manual_prior", mhx, max_v, 0.20))
                breakdown["manual_prior"] = {"hx": mhx, "ax": max_v, "weight": 0.20}

        if has_flashscore:
            fhx, fax = float(feats["flashscore_hx"]), float(feats["flashscore_ax"])
            found.append(("flashscore", fhx, fax, 0.20))
            breakdown["flashscore"] = {"hx": fhx, "ax": fax, "weight": 0.20}

        if not found:
            if return_breakdown:
                return 1.35, 1.15, "default_baseline", False, {}
            return 1.35, 1.15, "default_baseline", False

        if not self.blend_sources or len(found) == 1:
            src, hx, ax, _w = found[0]
            if return_breakdown:
                return hx, ax, src, False, breakdown
            return hx, ax, src, False

        w_sum = sum(x[3] for x in found)
        hx_blend = round(sum(x[1] * x[3] for x in found) / w_sum, 3)
        ax_blend = round(sum(x[2] * x[3] for x in found) / w_sum, 3)
        src_label = "+".join(x[0] for x in found)
        hadj = bool(feats.get("home_adjusted", False)) and is_real and not force_refresh
        if return_breakdown:
            return hx_blend, ax_blend, src_label, hadj, breakdown
        return hx_blend, ax_blend, src_label, hadj

    def enrich_games(self, games, feats_dict=None, match_history=None, force_refresh=False):
        feats_dict = dict(feats_dict or {})
        leagues = sorted({
            (feats_dict.get(g.get("id", idx), {}).get("league_hint") or g.get("league"))
            for idx, g in enumerate(games) if g.get("league")
        })
        if leagues and self.allow_network:
            def _warm_league(lg):
                self.fetch_understat_league(lg)
                self.fetch_espn_standings(lg)
                self.fetch_openfootball_league(lg)

            with ThreadPoolExecutor(max_workers=min(6, len(leagues))) as pool:
                list(pool.map(_warm_league, leagues))
            for lg in leagues:
                if lg in FBREF_LEAGUES:
                    self.fetch_fbref_league(lg)

        for idx, g in enumerate(games):
            gid = g.get("id", idx)
            f = dict(feats_dict.get(gid, {}))
            hx, ax, src, home_adj, breakdown = self.pull_hx_ax(
                g, f, match_history=match_history, return_breakdown=True, force_refresh=force_refresh
            )
            f["hx"] = hx
            f["ax"] = ax
            f["xg_source"] = src
            f["home_adjusted"] = home_adj
            f["xg_breakdown"] = breakdown
            if any(k in breakdown for k in ("understat", "fbref", "fbref_manual", "flashscore", "espn", "openfootball", "history", "odds_implied")):
                f["real"] = True
            feats_dict[gid] = f
        return feats_dict

    def diagnose_games(self, games, feats_dict=None, match_history=None):
        enriched = self.enrich_games(games, feats_dict=feats_dict, match_history=match_history, force_refresh=True)
        report = []
        for idx, g in enumerate(games):
            gid = g.get("id", idx)
            f = enriched.get(gid, {})
            report.append({
                "id": gid,
                "match": f"{g.get('home')} vs {g.get('away')}",
                "league": g.get("league"),
                "blended_hx": f.get("hx"),
                "blended_ax": f.get("ax"),
                "xg_source": f.get("xg_source"),
                "sources": f.get("xg_breakdown", {}),
            })
        return {"games": report, "fetch_errors": dict(self.fetch_errors), "io_errors": list(IO_ERRORS)}


# ================= A. AUTO FORM PULL (ALIGNED SEASON SLUG) =================
class AutoFormProvider:
    def __init__(self, timeout=6, season=None, allow_network=True):
        self.timeout = timeout
        self.allow_network = bool(allow_network)
        now = datetime.now()
        self.season = season or (now.year if now.month >= 7 else now.year - 1)
        self.cache = {}

    def _fetch(self, url):
        if not self.allow_network:
            return ""
        try:
            with _urlopen_resilient(url, timeout=self.timeout) as r:
                return r.read().decode("utf-8", errors="ignore")
        except Exception as e:
            _record_io_error(f"AutoForm {url}", e)
            return ""

    def from_openfootball(self, code="en.1"):
        yr2 = str(self.season + 1)[-2:]
        season_slug = f"{self.season}-{yr2}"
        cache_key = f"{season_slug}/{code}"
        if cache_key in self.cache:
            return self.cache[cache_key]
        txt = ""
        for slug_try in (season_slug, str(self.season)):
            txt = self._fetch(f"https://raw.githubusercontent.com/openfootball/football.json/master/{slug_try}/{code}.json")
            if txt:
                break
        if not txt:
            return {}
        try:
            data = json.loads(txt)
        except Exception:
            return {}
        out = {}
        for m in data.get("matches", [])[-500:]:
            h = _norm_team(m.get("team1", ""))
            a = _norm_team(m.get("team2", ""))
            sc = (m.get("score") or {}).get("ft")
            if not isinstance(sc, list) or len(sc) != 2 or not h or not a:
                continue
            hg, ag = float(sc[0]), float(sc[1])
            rh = "W" if hg > ag else ("D" if hg == ag else "L")
            ra = "L" if hg > ag else ("D" if hg == ag else "W")
            d = m.get("date", "2026-01-01")
            out.setdefault(h, []).append((d, rh))
            out.setdefault(a, []).append((d, ra))
        trimmed = {k: sorted(v)[-10:] for k, v in out.items()}
        self.cache[cache_key] = trimmed
        return trimmed

    def get_form_data(self, games, league_map=None):
        merged = {}
        if not self.allow_network:
            return merged
        lmap = league_map or OPENFOOTBALL_LEAGUES
        codes = sorted({lmap[g.get("league")] for g in games if g.get("league") in lmap})
        if codes:
            with ThreadPoolExecutor(max_workers=min(6, len(codes))) as pool:
                for res in pool.map(self.from_openfootball, codes):
                    merged.update(res)
        return merged


# ================= SPORTS: DIRECTIONAL POSITIONAL INJURIES =================
INJURY_ATT_W = {
    "GK": 0.005,
    "FW": 0.060, "FWD": 0.060, "ATT": 0.060,
    "MF": 0.035, "MID": 0.035,
    "DF": 0.010, "DEF": 0.010,
    "UNKNOWN": 0.025,
}
INJURY_DEF_W = {
    "GK": 0.065,
    "FW": 0.005, "FWD": 0.005, "ATT": 0.005,
    "MF": 0.020, "MID": 0.020,
    "DF": 0.045, "DEF": 0.045,
    "UNKNOWN": 0.025,
}


def parse_injury_impact(out_spec):
    if not out_spec:
        return 0.0, 0.0
    if isinstance(out_spec, (int, float)):
        val = min(0.25, 0.03 * float(out_spec))
        return val, val * 0.65
    att = 0.0
    dfn = 0.0
    if isinstance(out_spec, str):
        s = out_spec.strip()
        if not s:
            return 0.0, 0.0
        for part in s.split(","):
            part = part.strip()
            if not part:
                continue
            if ":" in part:
                kv = part.split(":")
                pos = (kv[0] or "UNKNOWN").strip().upper()
                try:
                    cnt = float(kv[1]) if len(kv) > 1 and kv[1].strip() else 1.0
                except ValueError:
                    cnt = 1.0
                att += INJURY_ATT_W.get(pos, 0.025) * cnt
                dfn += INJURY_DEF_W.get(pos, 0.025) * cnt
            else:
                try:
                    n = float(part)
                    att += 0.03 * n
                    dfn += 0.02 * n
                except ValueError:
                    pos = part.upper()
                    att += INJURY_ATT_W.get(pos, 0.025)
                    dfn += INJURY_DEF_W.get(pos, 0.025)
        return min(0.25, att), min(0.25, dfn)
    if isinstance(out_spec, dict):
        for pos, n in out_spec.items():
            p = str(pos).upper()
            att += INJURY_ATT_W.get(p, 0.025) * float(n)
            dfn += INJURY_DEF_W.get(p, 0.025) * float(n)
        return min(0.25, att), min(0.25, dfn)
    if isinstance(out_spec, list):
        for item in out_spec:
            p = str(item.get("pos", "UNKNOWN")).upper() if isinstance(item, dict) else str(item).upper()
            att += INJURY_ATT_W.get(p, 0.025)
            dfn += INJURY_DEF_W.get(p, 0.025)
        return min(0.25, att), min(0.25, dfn)
    return 0.0, 0.0


def injury_penalty(out_list):
    att, _dfn = parse_injury_impact(out_list)
    return round(att, 4)


# ================= SPORTS: AUTOPICKER + JACKPOT V4.2/v5.8 ENGINE =================
class AutoPicker:
    def __init__(self, elo, xg, form=None, jackpot=None, xg_provider=None, calibration_engine=None, reasoner=None):
        self.elo = elo
        self.xg = xg
        self.form = form
        self.jackpot = jackpot
        self.xg_provider = xg_provider or AutoXGProvider(allow_network=False)
        self.calibration_engine = calibration_engine
        self.reasoner = reasoner

    def draw_trap_score(self, feats):
        pos_diff = abs(float(feats.get("pos_diff", 0) or 0))
        avg_goals = float(feats.get("avg_goals", 2.5) or 2.5)
        ref_cards = float(feats.get("ref_cards", 3.5) or 3.5)
        score = 0.0
        if pos_diff <= 3:
            score += 0.30
        if avg_goals <= 2.2:
            score += 0.30
        if ref_cards >= 4.5:
            score += 0.20
        return min(1.0, score)

    def pick_one(self, game, feats=None, h_out=0, a_out=0, match_history=None):
        feats = dict(feats or {})
        home = game.get("home", "")
        away = game.get("away", "")
        league = game.get("league", "EPL")
        tier = str(feats.get("tier", game.get("tier", "top"))).lower()
        real_xg = bool(feats.get("real", game.get("real", False)))
        odds = game.get("odds", {}) or {}

        if feats.get("hx") is None or feats.get("ax") is None:
            hx, ax, xg_src, home_adj, breakdown = self.xg_provider.pull_hx_ax(
                game, feats, match_history=match_history, return_breakdown=True
            )
        else:
            hx = float(feats["hx"])
            ax = float(feats["ax"])
            xg_src = feats.get("xg_source", "manual")
            home_adj = bool(feats.get("home_adjusted", False))
            breakdown = dict(feats.get("xg_breakdown", {}))
            if feats.get("flashscore_hx") is not None and feats.get("flashscore_ax") is not None and "flashscore" not in breakdown:
                fhx, fax = float(feats["flashscore_hx"]), float(feats["flashscore_ax"])
                hx = round(hx * 0.80 + fhx * 0.20, 3)
                ax = round(ax * 0.80 + fax * 0.20, 3)
                breakdown["flashscore"] = {"hx": fhx, "ax": fax, "weight": 0.20}
                xg_src = f"{xg_src}+flashscore"

        if not real_xg and xg_src in ("manual", "manual_prior", "default_baseline"):
            hx = hx * 0.80 + 1.35 * 0.20
            ax = ax * 0.80 + 1.35 * 0.20

        h_att_loss, h_def_weak = parse_injury_impact(h_out)
        a_att_loss, a_def_weak = parse_injury_impact(a_out)
        hx_adj = max(0.05, hx * (1.0 - h_att_loss) * (1.0 + a_def_weak * 0.85))
        ax_adj = max(0.05, ax * (1.0 - a_att_loss) * (1.0 + h_def_weak * 0.85))

        if self.form is not None:
            fh = self.form.form_60_40(home) - 0.5
            fa = self.form.form_60_40(away) - 0.5
            hx_adj = max(0.05, hx_adj + fh * 0.30)
            ax_adj = max(0.05, ax_adj + fa * 0.30)

        p1, px, p2 = self.xg.probs(hx_adj, ax_adj, league, is_home=(not home_adj))

        if feats.get("elo_h") is not None and feats.get("elo_a") is not None:
            elo_edge = 1.0 / (1.0 + 10.0 ** (-(float(feats["elo_h"]) - float(feats["elo_a"])) / 400.0)) - 0.5
        else:
            elo_edge = self.elo.edge(home, away, include_home_adv=False) if self.elo else 0.0
        shift = max(-0.08, min(0.08, elo_edge * 0.15))
        p1 = clamp_prob(p1 + shift)
        p2 = clamp_prob(p2 - shift)

        ref_cards = float(feats.get("ref_cards", 3.5) or 3.5)
        trap = self.draw_trap_score(feats)
        ref_mult = 1.15 if ref_cards >= 5.5 else (1.10 if ref_cards >= 4.5 else 1.0)
        if trap >= 0.60:
            ref_mult = max(ref_mult, 1.10)
        if ref_mult > 1.0:
            px = clamp_prob(px * ref_mult)

        total = p1 + px + p2
        p1, px, p2 = p1 / total, px / total, p2 / total

        floor = LEAGUE_DRAW_FLOOR.get(league, 0.28)
        if px < floor and (p1 + p2) > 0:
            scale = (1.0 - floor) / (p1 + p2)
            p1 *= scale
            p2 *= scale
            px = floor

        try:
            o1, ox, o2 = float(odds["1"]), float(odds["X"]), float(odds["2"])
            if o1 <= 1.0 or ox <= 1.0 or o2 <= 1.0:
                raise ValueError("Invalid odds <= 1.0")
            inv = [1.0 / o1, 1.0 / ox, 1.0 / o2]
            margin = sum(inv)
            crowd_1, crowd_x, crowd_2 = inv[0] / margin, inv[1] / margin, inv[2] / margin
        except Exception:
            crowd_1 = crowd_x = crowd_2 = 1.0 / 3.0

        edge_1, edge_x, edge_2 = p1 - crowd_1, px - crowd_x, p2 - crowd_2
        score_1, score_x, score_2 = p1 + edge_1 * 0.5, px + edge_x * 0.5, p2 + edge_2 * 0.5
        scores = [("1", score_1, edge_1), ("X", score_x, edge_x), ("2", score_2, edge_2)]
        scores.sort(key=lambda x: x[1], reverse=True)

        pick = scores[0][0]
        second = scores[1][0]
        score_margin = round(scores[0][1] - scores[1][1], 4)
        entropy = round(shannon_entropy([p1, px, p2]), 4)

        canon_rule = infer_v471_rule(feats, hx_adj, ax_adj)
        rule_w = 1.0
        if self.calibration_engine is not None:
            rule_w = float(getattr(self.calibration_engine, "rule_weights", {}).get(canon_rule, 1.0))

        reasons = [f"[{xg_src}]", f"Home x{LEAGUE_HOME_ADV.get(league, 1.12):.2f}", f"{canon_rule}(w={rule_w:.2f})"]
        if abs(shift) > 1e-4:
            reasons.append(f"Elo {elo_edge:+.3f}")
        if h_att_loss > 0 or h_def_weak > 0 or a_att_loss > 0 or a_def_weak > 0:
            reasons.append(f"Inj H(-{h_att_loss:.2f}/+{h_def_weak:.2f}) A(-{a_att_loss:.2f}/+{a_def_weak:.2f})")
        if ref_mult > 1.0:
            reasons.append(f"Ref {ref_cards:.1f} -> X x{ref_mult:.2f}")

        if abs(scores[0][1] - scores[1][1]) < 0.03 and scores[1][2] > 0.10 and scores[0][2]< 0.02:
            pick, second = scores[1][0], scores[0][0]
            reasons.append(f"EV flip ({scores[1][2]:+.3f})")
        elif tier == "lower" and (max(p1, px, p2) < 0.38 or abs(p1 - p2) < 0.08):
            if pick != "X":
                second = pick
                pick = "X"
            else:
                second = "1" if score_1 >= score_2 else "2"
            reasons.append("coin-flip->X")
        elif trap >= 0.60 and pick != "X" and edge_x > 0.03:
            second = pick
            pick = "X"
            reasons.append(f"DrawTrap {trap:.2f}")

        u_vote = understat_pick(
            {"npxG_per_game": hx_adj, "npxGA_per_game": ax_adj, "xPTS": float(feats.get("elo_h", 1500)) / 30.0},
            {"npxG_per_game": ax_adj, "npxGA_per_game": hx_adj, "xPTS": float(feats.get("elo_a", 1500)) / 30.0},
        )
        o_vote = ["1", "X", "2"][[crowd_1, crowd_x, crowd_2].index(max(crowd_1, crowd_x, crowd_2))]
        f_vote = pick
        n_vote = "X" if (h_att_loss > 0.05 or a_att_loss > 0.05) else pick
        votes_4 = {"understat": u_vote, "odds": o_vote, "form": f_vote, "news": n_vote}
        u_consensus = all_plus_understat_pick(votes_4)
        if u_consensus["strong"] and u_consensus["pick"] != pick and score_margin < 0.05:
            second = pick
            pick = u_consensus["pick"]
            reasons.append(f"ALL+Understat {pick} ({u_consensus['confidence']})")

        if second == pick:
            alts = [s[0] for s in scores if s[0] != pick]
            second = alts[0] if alts else ("X" if pick != "X" else "1")

        base_conf = max(p1, px, p2)
        if self.calibration_engine is not None and rule_w != 1.0:
            base_conf = clamp_prob(base_conf * (0.95 + 0.05 * rule_w))

        info = {
            "p1": round(p1, 4), "px": round(px, 4), "p2": round(p2, 4),
            "crowd": [round(crowd_1, 4), round(crowd_x, 4), round(crowd_2, 4)],
            "elo_edge": round(elo_edge, 4), "trap": round(trap, 2),
            "edge_1": round(edge_1, 4), "edge_x": round(edge_x, 4), "edge_2": round(edge_2, 4),
            "hx_adj": round(hx_adj, 3), "ax_adj": round(ax_adj, 3),
            "xg_source": xg_src, "xg_breakdown": breakdown,
            "votes_4": votes_4,
            "all_plus_understat": u_consensus,
            "confidence": round(base_conf, 4),
            "rule": canon_rule,
            "rule_weight": round(rule_w, 3),
            "entropy": entropy,
            "score_margin": score_margin,
            "gap": round(abs(p1 - p2), 4),
            "pick": pick,
            "second": second,
            "reason": " | ".join(reasons),
        }

        pick, info = apply_triple_lock(pick, info, feats)
        info["pick"] = pick
        return pick, info

    def pick_all(self, mega_17, feats_dict=None, injuries_dict=None, match_history=None, min_x_quota=5, n_doubles=3, auto_enrich=True):
        feats_dict = dict(feats_dict or {})
        if auto_enrich and self.xg_provider is not None:
            feats_dict = self.xg_provider.enrich_games(mega_17, feats_dict=feats_dict, match_history=match_history)
        injuries_dict = injuries_dict or {}
        rows = []
        for idx, g in enumerate(mega_17):
            gid = g.get("id", idx)
            inj = injuries_dict.get(gid, injuries_dict.get(str(gid), (0, 0)))
            if isinstance(inj, (tuple, list)) and len(inj) == 2:
                h_out, a_out = inj
            elif isinstance(inj, dict):
                h_out, a_out = inj.get("home", 0), inj.get("away", 0)
            else:
                h_out, a_out = inj, 0
            pick, info = self.pick_one(g, feats_dict.get(gid, feats_dict.get(str(gid), {})), h_out, a_out, match_history=match_history)
            rows.append({"id": gid, "idx": idx, "game": g, "pick": pick, "info": info})

        effective_x_quota = min_x_quota if len(rows) >= 17 else min(3, min_x_quota)
        x_count = sum(1 for r in rows if r["pick"] == "X")
        if x_count < effective_x_quota:
            cands = [r for r in rows if r["pick"] != "X"]
            cands.sort(key=lambda r: (
                1 if r["info"].get("triple_lock_conf") == "HIGH" else 0,
                r["info"]["gap"] - r["info"]["px"],
                -r["info"]["px"],
            ))
            for r in cands[: max(0, effective_x_quota - x_count)]:
                r["info"]["second"] = r["pick"]
                r["pick"] = "X"
                r["info"]["pick"] = "X"
                r["info"]["reason"] += " | X-quota"

        code = [r["pick"] for r in rows]
        details = {r["id"]: r["info"] for r in rows}

        chaos = sorted(rows, key=lambda r: (-r["info"]["entropy"], r["info"]["score_margin"]))[:n_doubles]
        combos = []
        if chaos:
            def backtrack(pos, cur):
                if pos == len(chaos):
                    combos.append(",".join(cur))
                    return
                target = chaos[pos]
                opts = [target["pick"]]
                if target["info"]["second"] != target["pick"]:
                    opts.append(target["info"]["second"])
                for opt in opts:
                    nxt = list(cur)
                    nxt[target["idx"]] = opt
                    backtrack(pos + 1, nxt)

            backtrack(0, code)

        return {
            "code": code,
            "code_str": ",".join(code),
            "details": details,
            "doubles": [
                {
                    "game_num": r["idx"] + 1,
                    "match": f"{r['game'].get('home')} vs {r['game'].get('away')}",
                    "pair": f"{r['pick']}/{r['info']['second']}",
                    "entropy": r["info"]["entropy"],
                    "margin": r["info"]["score_margin"],
                }
                for r in chaos
            ],
            "backup_combos": combos,
        }


# ================= TIER 1 FAST DETERMINISTIC ENGINE =================
@dataclass
class Decision:
    action: str          # TRADE / HOLD / PASS / PICK_1 / PICK_X / PICK_2
    prob: float          # calibrated prob
    raw_prob: float
    ev: float            # net EV %
    ev_cost: float       # EV / Cost multiple
    kelly: float         # capped kelly 0-0.08
    stake_kes: float
    pick: str = ""       # 1 / X / 2 for jackpot
    second: str = ""
    reason: str = ""
    blocked: bool = False
    tier: str = "1_6M"

    def to_dict(self):
        return asdict(self)


class Tier1Engine:
    def __init__(self, bankroll_kes=462500, rules_frozen=True):
        self.bankroll = float(bankroll_kes)
        self.rules_frozen = bool(rules_frozen)

    def injury_impact(self, out_list):
        return parse_injury_impact(out_list)

    def calibrate(self, raw, base_rate=0.50, weight=0.25):
        return round(float(raw) * (1.0 - weight) + base_rate * weight, 4)

    def kelly(self, prob, odds, cap=MAX_KELLY):
        if odds <= 1.01:
            return 0.0
        b = odds - 1.0
        q = 1.0 - prob
        k = (prob * b - q) / b
        return round(max(0.0, min(cap, k)), 4)

    def kelly_asym(self, prob, upside, downside, cap=MAX_KELLY):
        """Kelly fraction for a trade with a defined stop: win +upside, lose -downside (both fractions of price).

        f* = p/downside - q/upside. The plain odds-based Kelly ignores the stop-loss and
        returns 0 for most asymmetric NSE set-ups, so stakes were always zero."""
        upside = float(upside)
        downside = float(downside)
        if upside <= 0.0 or downside <= 0.0:
            return 0.0
        k = prob / downside - (1.0 - prob) / upside
        return round(max(0.0, min(cap, k)), 4)

    def freeze_check(self, rule_name, today=None):
        today = today or date.today()
        tiers = {
            "MIN_PROB": "1_6M", "RISK_OFF_MIN_PROB": "1_6M", "MAX_KELLY": "1_6M",
            "FREEZE_UNTIL": "1_6M", "MIN_EV_TO_COST_MULT": "1_6M",
            "MIN_TRADE_KES": "2_1M", "T_BILL_DAILY_PCT": "2_1M",
            "SUN": "3_1W", "MEGA_17": "3_1W",
        }
        tier = tiers.get(rule_name, "1_6M")
        if tier == "1_6M":
            if self.rules_frozen and today < date.fromisoformat(FREEZE_UNTIL):
                return {"allowed": False, "reason": f"{rule_name} Tier 1 FROZEN until {FREEZE_UNTIL}", "tier": tier}
            return {"allowed": True, "reason": f"{rule_name} Tier 1 - freeze expired", "tier": tier}
        if tier == "2_1M":
            return {"allowed": today.day == 1, "reason": "Tier 2 - 1st only", "tier": tier}
        if tier == "3_1W":
            return {"allowed": today.weekday() == 6, "reason": "Tier 3 - Sunday only", "tier": tier}
        return {"allowed": False, "reason": "Unknown", "tier": tier}

    def draw_trap(self, pos_diff=99, avg_goals=2.5, ref_cards=3.5):
        s = 0.0
        if abs(float(pos_diff)) <= 3:
            s += 0.30
        if float(avg_goals) <= 2.2:
            s += 0.30
        if float(ref_cards) >= 4.5:
            s += 0.20
        return min(1.0, s)

    def decide_nse(self, price, target, stop, raw_prob, odds=1.0, cost_kes=1000, cbk_day=False, days_to_earnings=999):
        if days_to_earnings <= 2:
            return Decision("PASS", 0.0, float(raw_prob), 0.0, 0.0, 0.0, 0.0, reason=f"Earnings in {days_to_earnings}d - skip", blocked=True)
        price = float(price)
        target = float(target)
        stop = float(stop)
        raw_prob = float(raw_prob)
        prob = self.calibrate(raw_prob, base_rate=0.50)
        upside = (target - price) / price if price else 0.0
        downside = (price - stop) / price if price else 0.0
        ev = prob * upside - (1.0 - prob) * downside
        ev_cost = (ev * self.bankroll) / max(1.0, float(cost_kes)) if cost_kes else 0.0
        min_p = TIER1_RISK_OFF_MIN_PROB if cbk_day else MIN_PROB
        if float(odds) > 1.01:
            k_base = self.kelly(prob, float(odds))
        else:
            k_base = self.kelly_asym(prob, upside, downside)
        k = round(k_base * (0.6 if cbk_day else 1.0), 4)
        if prob < min_p or ev_cost < MIN_EV_TO_COST_MULT:
            return Decision(
                "HOLD", prob, raw_prob, round(ev * 100.0, 2), round(ev_cost, 1), 0.0, 0.0,
                reason=f"Prob {prob} < {min_p} OR EV/Cost {ev_cost:.1f}x < {MIN_EV_TO_COST_MULT}x",
            )
        return Decision(
            "TRADE", prob, raw_prob, round(ev * 100.0, 2), round(ev_cost, 1), k,
            round(k * self.bankroll),
            reason=f"TRADE: prob {prob} EV {ev * 100.0:.1f}% EV/Cost {ev_cost:.1f}x Kelly {k * 100.0:.1f}%",
        )

    def _poisson(self, hx, ax, db=0.28, hadv=1.12):
        p1 = px = p2 = 0.0
        for i in range(7):
            for j in range(7):
                p = poisson(hx * hadv, i) * poisson(ax, j)
                if i > j:
                    p1 += p
                elif i == j:
                    px += p
                else:
                    p2 += p
        s = p1 + px + p2 or 1.0
        p1, px, p2 = p1 / s, px / s, p2 / s
        if px < db and (p1 + p2) > 0:
            scale = (1.0 - db) / (p1 + p2)
            p1 *= scale
            p2 *= scale
            px = db
        return [p1, px, p2]

    def _clamp(self, x):
        return max(0.01, min(0.95, float(x)))

    def decide_jackpot(self, games):
        out = []
        for g in games:
            hx = float(g.get("hx", 1.35))
            ax = float(g.get("ax", 1.15))
            if not g.get("real", False):
                hx = hx * 0.8 + 1.35 * 0.2
                ax = ax * 0.8 + 1.35 * 0.2
            h_att, h_def = self.injury_impact(g.get("out_h", []))
            a_att, a_def = self.injury_impact(g.get("out_a", []))
            hx_adj = max(0.05, hx * (1.0 - h_att) * (1.0 + a_def * 0.85))
            ax_adj = max(0.05, ax * (1.0 - a_att) * (1.0 + h_def * 0.85))
            league = g.get("league", "EPL")
            db = LEAGUE_DRAW_FLOOR.get(league, 0.28)
            hadv = LEAGUE_HOME_ADV.get(league, 1.12)
            m = self._poisson(hx_adj, ax_adj, db, hadv)
            elo_edge = 1.0 / (1.0 + 10.0 ** (-(float(g.get("elo_h", 1500)) - float(g.get("elo_a", 1500))) / 400.0)) - 0.5
            shift = max(-0.08, min(0.08, elo_edge * 0.15))
            p1, px, p2 = self._clamp(m[0] + shift), self._clamp(m[1]), self._clamp(m[2] - shift)
            dt = self.draw_trap(g.get("pos_diff", 99), g.get("avg_goals", 2.5), g.get("ref_cards", 3.5))
            if dt >= 0.6:
                px = min(0.55, px + 0.08)
                p1 = max(0.05, p1 - 0.04)
                p2 = max(0.05, p2 - 0.04)
            tot = p1 + px + p2
            p1, px, p2 = p1 / tot, px / tot, p2 / tot
            probs = [round(p1, 3), round(px, 3), round(p2, 3)]
            pick_idx = probs.index(max(probs))
            pick = ["1", "X", "2"][pick_idx]
            second = ["1", "X", "2"][sorted(range(3), key=lambda i: probs[i])[-2]]
            out.append({
                **g,
                "hx_adj": round(hx_adj, 2),
                "ax_adj": round(ax_adj, 2),
                "probs": probs,
                "pick": pick,
                "second": second,
                "draw_trap": round(dt, 2),
                "reason": f"xG {hx_adj:.2f}/{ax_adj:.2f} EloShift {shift:+.2f} Trap {dt:.1f}",
            })

        n = len(out)
        need_x = 5 if n >= 17 else (3 if n >= 13 else (1 if n >= 1 and any(r["draw_trap"] >= 0.6 for r in out) else 0))
        xc = sum(1 for r in out if r["pick"] == "X")
        if xc < need_x:
            cands = sorted(
                [r for r in out if r["pick"] != "X"],
                key=lambda r: (abs(r["probs"][0] - r["probs"][2]) - r["probs"][1], -r["draw_trap"]),
            )
            for r in cands[: need_x - xc]:
                r["second"] = r["pick"]
                r["pick"] = "X"
                r["reason"] += " • X-quota"
        code = ",".join(r["pick"] for r in out)
        tokens = code.split(",") if code else []
        counts = {k: tokens.count(k) for k in ["1", "X", "2"]}
        return {"games": out, "code": code, "counts": counts, "status": "RUNNING"}


def infer(payload: dict):
    e = Tier1Engine()
    if payload.get("type") == "nse":
        return e.decide_nse(**{k: v for k, v in payload.items() if k != "type"}).to_dict()
    if payload.get("type") == "jackpot":
        return e.decide_jackpot(payload.get("games", []))
    return {"error": "type must be nse or jackpot"}


# ================= C. CALIBRATION LOG =================
def brier(probs, outcome_idx):
    return sum((p - (1.0 if i == outcome_idx else 0.0)) ** 2 for i, p in enumerate(probs))


def log_calibration(results, probs_by_rule, path="calibration.json"):
    idx_map = {"1": 0, "X": 1, "2": 2}
    log = load_json(path, [])
    entry = {"date": datetime.now().isoformat()[:10], "n": len(results)}
    for rule, probs_list in probs_by_rule.items():
        scores = [brier(p, idx_map[r]) for p, r in zip(probs_list, results) if r in idx_map]
        entry[rule] = round(sum(scores) / len(scores), 4) if scores else None
        hits = sum(
            1 for p, r in zip(probs_list, results)
            if r in idx_map and ["1", "X", "2"][max(range(3), key=lambda i: p[i])] == r
        )
        entry[rule + "_hit"] = f"{hits}/{len(scores)}"
    log.append(entry)
    save_json_atomic(path, log)
    return entry


# ================= HTML EXPORTER: JACKPOT V4.2 PRO =================
def export_jackpot_v4_html(fixtures, out_path="jackpot_v4_pro.html", feats_dict=None, injuries_dict=None):
    normalized_fix = []
    feats_dict = feats_dict or {}
    injuries_dict = injuries_dict or {}
    for idx, item in enumerate(fixtures):
        if isinstance(item, dict):
            gid = item.get("id", idx + 1)
            f = feats_dict.get(gid, feats_dict.get(str(gid), {}))
            odds = item.get("odds", {}) or {}
            inj = injuries_dict.get(gid, injuries_dict.get(str(gid), (0, 0)))
            h_out, a_out = inj if isinstance(inj, (tuple, list)) and len(inj) == 2 else (0, 0)
            normalized_fix.append([
                item.get("home", ""),
                item.get("away", ""),
                item.get("league", "EPL"),
                float(odds.get("1", 2.50)),
                float(odds.get("X", 3.30)),
                float(odds.get("2", 2.70)),
                float(f.get("hx", 1.35)),
                float(f.get("ax", 1.15)),
                float(f.get("elo_h", 1500)),
                float(f.get("elo_a", 1500)),
                h_out,
                a_out,
                float(f.get("ref_cards", 4.0)),
                str(f.get("tier", item.get("tier", "top"))),
                bool(f.get("real", item.get("real", False))),
            ])
        else:
            normalized_fix.append(list(item))

    fix_json = json.dumps(normalized_fix)
    home_adv_json = json.dumps(LEAGUE_HOME_ADV)
    base_json = json.dumps(LEAGUE_DRAW_FLOOR)
    draw_mult_json = json.dumps(LEAGUE_DRAW_MULT)

    doc = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Jackpot v4.2 Pro — Hardened Engine</title>
<style>
body{{font-family:system-ui,sans-serif;background:#0f172a;color:#e2e8f0;margin:0;padding:12px}}
h1{{font-size:20px;margin:0 0 4px}} p{{color:#94a3b8;font-size:13px;margin:0 0 12px}}
.card{{background:#1e293b;border-radius:12px;padding:12px;margin-bottom:10px;overflow-x:auto}}
.row{{display:grid;grid-template-columns:26px 155px 56px 56px 56px 56px 56px 52px 52px 54px 54px 46px 62px 34px;gap:5px;align-items:center;font-size:11px;min-width:950px}}
.row.head{{color:#94a3b8;font-weight:700}}
input,select,textarea{{width:100%;background:#0f172a;color:#fff;border:1px solid #334155;border-radius:8px;padding:6px;box-sizing:border-box}}
button{{background:#22c55e;color:#000;border:0;border-radius:10px;padding:12px 16px;font-weight:800;width:100%;font-size:15px;cursor:pointer}}
button.sec{{background:#334155;color:#fff;margin-top:8px}}
#code{{font-size:18px;font-weight:800;background:#022c22;padding:12px;border-radius:10px;word-break:break-all;margin:8px 0}}
table{{width:100%;font-size:12px;border-collapse:collapse}} td,th{{padding:6px;border-bottom:1px solid #334155;text-align:left}}
.warn{{color:#fbbf24;font-size:12px}} .small{{font-size:11px;color:#94a3b8}}
.flex{{display:flex;gap:8px;flex-wrap:wrap}}
</style></head><body>
<h1>Jackpot v4.2 Pro — Entropy Doubles + Positional Injuries + Draw Floor</h1>
<p>Dixon-Coles | League Draw Mult &amp; Floor | Directional GK/DF/MF/FW Injuries | JSON Import/Export</p>

<div class="card">
<div id="counts">1s: 0 | Xs: 0 | 2s: 0</div>
<div id="warn" class="warn"></div>
<div id="code">Run to get code</div>
<button onclick="run()">RUN V4.2</button>
<div class="flex">
  <button class="sec" style="flex:1" onclick="showDoubles()">SHOW 3-DOUBLE BACKUP (ENTROPY RANKED)</button>
  <button class="sec" style="max-width:180px" onclick="copyCode()">COPY CODE</button>
</div>
<div id="doubles" style="margin-top:8px"></div>
</div>

<div class="card">
<b>Backtest — paste results, e.g. 2,1,X,1...</b><br><br>
<input id="results" placeholder="2,1,1,1,X,1,X,X,1,1,1,X,X,X,1,X,1">
<div class="flex">
  <button class="sec" style="flex:1" onclick="score()">SCORE THIS SLIP</button>
  <button class="sec" style="max-width:140px;background:#7f1d1d" onclick="clearLog()">CLEAR LOG</button>
</div>
<div id="score" style="margin-top:8px"></div>
<div id="log" class="small" style="margin-top:6px"></div>
</div>

<div class="card">
<div class="row head"><span>#</span><span>Game</span><span>Odds 1</span><span>Odds X</span><span>Odds 2</span><span>hx</span><span>ax</span><span>Elo H</span><span>Elo A</span><span>Out H</span><span>Out A</span><span>Ref</span><span>Tier</span><span>Real</span></div>
<div id="games"></div>
</div>

<div class="card">
  <b>Fixtures JSON Sync (Import / Export Weekly Card)</b>
  <div class="flex" style="margin:6px 0">
    <button class="sec" style="flex:1" onclick="exportJSON()">EXPORT CURRENT FIXTURES JSON</button>
    <button class="sec" style="flex:1" onclick="importJSON()">LOAD JSON BELOW</button>
  </div>
  <textarea id="jsonBox" rows="3" placeholder="Paste FIX array JSON from Python AutoXGProvider..."></textarea>
</div>

<div class="card"><b>Home Adv by League</b><div id="homeadv" class="small" style="margin-bottom:8px"></div><b>Details</b><div id="details"></div></div>

<script>
let FIX = {fix_json};
const BASE = {base_json};
const HOME_ADV = {home_adv_json};
const DRAW_MULT = {draw_mult_json};
const INJ_ATT = {{GK:.005, FW:.060, FWD:.060, ATT:.060, MF:.035, MID:.035, DF:.010, DEF:.010, UNKNOWN:.025}};
const INJ_DEF = {{GK:.065, FW:.005, FWD:.005, ATT:.005, MF:.020, MID:.020, DF:.045, DEF:.045, UNKNOWN:.025}};

function escHtml(s){{ return String(s ?? "").replace(/[&<>"']/g, c => ({{"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}}[c])); }}
function numOr(v, d){{ let n = parseFloat(v); return Number.isFinite(n) ? n : d; }}
document.getElementById('homeadv').innerText = Object.entries(HOME_ADV).filter(([k]) => k.length <= 4).map(([k,v])=>`${{k}} ${{v.toFixed(2)}}`).join(" • ");
function pois(l,k){{let f=1;for(let i=2;i<=k;i++)f*=i;return Math.pow(l,k)*Math.exp(-l)/f;}}
function entropy(ps){{let h=0; ps.forEach(p=>{{if(p>1e-9)h-=p*Math.log(p);}}); return h;}}
function probs(hx,ax,db,homeAdv,drawMult){{
  let hx2=Math.max(.05,hx*homeAdv), ax2=Math.max(.05,ax), ph=0,px=0,pa=0;
  for(let h=0;h<8;h++)for(let a=0;a<8;a++){{
    let v=1;
    if(h==0&&a==0)v=1-(-.13*hx2*ax2);
    if(h==0&&a==1)v=1+(-.13*hx2);
    if(h==1&&a==0)v=1+(-.13*ax2);
    if(h==1&&a==1)v=1-(-.13);
    let p=pois(hx2,h)*pois(ax2,a)*Math.max(.01,v);
    if(h>a)ph+=p; else if(h==a)px+=p; else pa+=p;
  }}
  px*=drawMult; let t=ph+px+pa; ph/=t; px/=t; pa/=t;
  if(px<db && (ph+pa)>0){{ let scale=(1.0-db)/(ph+pa); ph*=scale; pa*=scale; px=db; }}
  return [ph,px,pa];
}}
function injImpact(s){{
  if(!s && s!==0) return [0,0];
  let str=String(s).trim();
  if(!str || str==="0") return [0,0];
  if(str.includes(":")){{
    let att=0, def=0;
    str.split(",").forEach(p=>{{
      let kv=p.split(":");
      let pos=(kv[0]||"UNKNOWN").trim().toUpperCase();
      let cnt=parseFloat(kv[1]||1)||0;
      att+=(INJ_ATT[pos]||.025)*cnt;
      def+=(INJ_DEF[pos]||.025)*cnt;
    }});
    return [Math.min(.25,att), Math.min(.25,def)];
  }}
  let n=parseFloat(str)||0;
  return [Math.min(.25,.03*n), Math.min(.25,.02*n)];
}}
function clamp(p){{return Math.max(.05,Math.min(.95,p));}}
function renderRows(){{
  let el=document.getElementById('games');
  el.innerHTML="";
  FIX.forEach((g,i)=>{{
    let d=document.createElement('div'); d.className='row';
    d.innerHTML=`<span>${{i+1}}</span><span>${{escHtml(g[0])}} vs ${{escHtml(g[1])}}</span>
    <input id="o1_${{i}}" value="${{escHtml(g[3])}}"><input id="ox_${{i}}" value="${{escHtml(g[4])}}"><input id="o2_${{i}}" value="${{escHtml(g[5])}}">
    <input id="hx_${{i}}" value="${{escHtml(g[6])}}"><input id="ax_${{i}}" value="${{escHtml(g[7])}}">
    <input id="eh_${{i}}" value="${{escHtml(g[8])}}"><input id="ea_${{i}}" value="${{escHtml(g[9])}}">
    <input id="oh_${{i}}" value="${{escHtml(g[10])}}" placeholder="GK:1"><input id="oa_${{i}}" value="${{escHtml(g[11])}}" placeholder="2">
    <input id="ref_${{i}}" value="${{escHtml(g[12])}}">
    <select id="tier_${{i}}"><option value="top" ${{g[13]=='top'?'selected':''}}>Top</option><option value="lower" ${{g[13]=='lower'?'selected':''}}>Lower</option></select>
    <input type="checkbox" id="real_${{i}}" ${{g[14]?'checked':''}}>`;
    el.appendChild(d);
  }});
}}
let last=[];
function run(){{
  last=[];
  FIX.forEach((g,i)=>{{
    let o1=Math.max(1.01, numOr(document.getElementById('o1_'+i).value, 2.50));
    let ox=Math.max(1.01, numOr(document.getElementById('ox_'+i).value, 3.30));
    let o2=Math.max(1.01, numOr(document.getElementById('o2_'+i).value, 2.70));
    let hx=Math.max(0.05, numOr(document.getElementById('hx_'+i).value, 1.35));
    let ax=Math.max(0.05, numOr(document.getElementById('ax_'+i).value, 1.15));
    let eh=numOr(document.getElementById('eh_'+i).value, 1500);
    let ea=numOr(document.getElementById('ea_'+i).value, 1500);
    let oh=document.getElementById('oh_'+i).value, oa=document.getElementById('oa_'+i).value;
    let ref=numOr(document.getElementById('ref_'+i).value, 3.5);
    let tier=document.getElementById('tier_'+i).value, real=document.getElementById('real_'+i).checked;
    if(!real){{hx=hx*.8+1.35*.2; ax=ax*.8+1.35*.2;}}
    let [hAtt,hDef]=injImpact(oh), [aAtt,aDef]=injImpact(oa);
    let hxAdj=Math.max(.05, hx*(1-hAtt)*(1+aDef*.85));
    let axAdj=Math.max(.05, ax*(1-aAtt)*(1+hDef*.85));
    let db=BASE[g[2]]||.28;
    let hadv=HOME_ADV[g[2]]||1.12;
    let dmult=DRAW_MULT[g[2]]||1.06;
    let m=probs(hxAdj,axAdj,db,hadv,dmult);
    let eloEdge=1/(1+Math.pow(10,-(eh-ea)/400))-.5;
    let shift=Math.max(-.08,Math.min(.08,eloEdge*.15));
    let p1=clamp(m[0]+shift), p2=clamp(m[2]-shift), px=clamp(m[1]);
    let refBoost=1; if(ref>=5.5)refBoost=1.15; else if(ref>=4.5)refBoost=1.10;
    if(refBoost>1) px=clamp(px*refBoost);
    let tot=p1+px+p2; p1/=tot; px/=tot; p2/=tot;
    if(px<db && (p1+p2)>0){{ let scale=(1.0-db)/(p1+p2); p1*=scale; p2*=scale; px=db; }}
    m=[p1,px,p2];
    let inv=[1/o1,1/ox,1/o2], s=inv.reduce((a,b)=>a+b,0), crowd=inv.map(x=>x/s);
    let edge=m.map((x,j)=>x-crowd[j]), score=m.map((x,j)=>x+edge[j]*.5);
    let ranked=score.map((v,j)=>[v,["1","X","2"][j],edge[j]]).sort((a,b)=>b[0]-a[0]);
    let pick=ranked[0][1], second=ranked[1][1], margin=ranked[0][0]-ranked[1][0];
    let reasons=[];
    if(shift!==0) reasons.push(`Elo ${{eh-ea>0?"+":""}}${{eh-ea}}`);
    if(hAtt>0||hDef>0||aAtt>0||aDef>0) reasons.push(`Inj H(-${{hAtt.toFixed(2)}}/+${{hDef.toFixed(2)}}) A(-${{aAtt.toFixed(2)}}/+${{aDef.toFixed(2)}})`);
    if(refBoost>1) reasons.push(`Ref ${{ref}} -> X x${{refBoost}}`);
    reasons.push(`Home ${{hadv}}`);
    if(Math.abs(ranked[0][0]-ranked[1][0])<0.03 && ranked[1][2]>0.10 && ranked[0][2]<0.02){{
      pick=ranked[1][1]; second=ranked[0][1]; reasons.push(`EV flip (${{ranked[1][2]>=0?"+":""}}${{ranked[1][2].toFixed(3)}})`);
    }} else if(tier=="lower" && (Math.max(...m)<.38 || Math.abs(m[0]-m[2])<.08)){{
      if(pick!=="X"){{ second=pick; pick="X"; }} else {{ second=(score[0]>=score[2])?"1":"2"; }} reasons.push("coin-flip->X");
    }}
    if(second===pick){{ let alt=ranked.find(x=>x[1]!==pick); second=alt?alt[1]:(pick!=="X"?"X":"1"); }}
    last.push({{id:i+1,game:g[0]+" vs "+g[1],hx:hxAdj,ax:axAdj,m,crowd,edge,pick,second,reasons:reasons.join(" • "),gap:Math.abs(m[0]-m[2]),ent:entropy(m),margin}});
  }});
  let xc=last.filter(r=>r.pick=="X").length;
  let minX=(last.length>=17)?5:3;
  if(xc<minX){{
    let cands=last.filter(r=>r.pick!="X").sort((a,b)=>(a.gap-a.m[1])-(b.gap-b.m[1]));
    for(let r of cands.slice(0,minX-xc)){{ r.second=r.pick; r.pick="X"; r.reasons+=" • X-quota"; }}
  }}
  let code=last.map(r=>r.pick).join(",");
  document.getElementById('code').innerText="CODE: "+code;
  document.getElementById('counts').innerText=`1s: ${{code.split(',').filter(x=>x=="1").length}} | Xs: ${{code.split(',').filter(x=>x=="X").length}} | 2s: ${{code.split(',').filter(x=>x=="2").length}}  |  v4.2 Pro`;
  document.getElementById('warn').innerText=last.filter(r=>r.reasons.includes("coin-flip")||r.reasons.includes("X-quota")).map(r=>`Game ${{r.id}} -> X (${{r.reasons}})`).join(" • ");
  document.getElementById('details').innerHTML="<table><tr><th>#</th><th>Game</th><th>hx/ax adj</th><th>Model v4.2</th><th>Crowd</th><th>Pick</th><th>Reasons</th></tr>"+last.map(r=>`<tr><td>${{r.id}}</td><td>${{escHtml(r.game)}}</td><td>${{r.hx.toFixed(2)}} / ${{r.ax.toFixed(2)}}</td><td>${{(r.m[0]*100).toFixed(0)}}% / ${{(r.m[1]*100).toFixed(0)}}% / ${{(r.m[2]*100).toFixed(0)}}%</td><td>${{(r.crowd[0]*100).toFixed(0)}}% / ${{(r.crowd[1]*100).toFixed(0)}}% / ${{(r.crowd[2]*100).toFixed(0)}}%</td><td><b>${{r.pick}}</b> (2nd ${{r.second}})</td><td>${{escHtml(r.reasons)}}</td></tr>`).join("")+"</table>";
}}
function showDoubles(){{
  if(!last.length) run();
  let chaos=[...last].sort((a,b)=>Math.abs(b.ent-a.ent)>1e-6?(b.ent-a.ent):(a.margin-b.margin)).slice(0,3);
  let combos=[];
  function build(idx, cur){{
    if(idx===chaos.length){{ combos.push(cur.join(",")); return; }}
    let r=chaos[idx];
    let opts=(r.second && r.second!==r.pick)?[r.pick,r.second]:[r.pick];
    opts.forEach(opt=>{{ let nxt=[...cur]; nxt[r.id-1]=opt; build(idx+1,nxt); }});
  }}
  build(0, last.map(r=>r.pick));
  document.getElementById('doubles').innerHTML="<b>Entropy Doubles:</b> "+chaos.map(r=>`Game ${{r.id}} ${{r.pick}}/${{r.second}} (H=${{r.ent.toFixed(2)}})`).join(" • ")+"<br><br>"+combos.map((c,i)=>`${{i+1}}. ${{c}}`).join("<br>");
}}
function copyCode(){{ if(!last.length) run(); let c=last.map(r=>r.pick).join(","); if(navigator.clipboard) navigator.clipboard.writeText(c); }}
function exportJSON(){{
  let out=FIX.map((g,i)=>[g[0], g[1], g[2], numOr(document.getElementById('o1_'+i).value, 2.50), numOr(document.getElementById('ox_'+i).value, 3.30), numOr(document.getElementById('o2_'+i).value, 2.70), numOr(document.getElementById('hx_'+i).value, 1.35), numOr(document.getElementById('ax_'+i).value, 1.15), numOr(document.getElementById('eh_'+i).value, 1500), numOr(document.getElementById('ea_'+i).value, 1500), document.getElementById('oh_'+i).value, document.getElementById('oa_'+i).value, numOr(document.getElementById('ref_'+i).value, 3.5), document.getElementById('tier_'+i).value, document.getElementById('real_'+i).checked]);
  document.getElementById('jsonBox').value=JSON.stringify(out);
}}
function importJSON(){{ try{{ let parsed=JSON.parse(document.getElementById('jsonBox').value); if(Array.isArray(parsed) && parsed.length){{ FIX=parsed; renderRows(); run(); }} }}catch(e){{ document.getElementById('warn').innerText="Invalid JSON: "+e.message; }} }}
function score(){{
  if(!last.length) run();
  let res=document.getElementById('results').value.split(",").map(s=>s.trim().toUpperCase()).filter(Boolean);
  if(res.length!=last.length){{document.getElementById('score').innerText="Need "+last.length+" results"; return;}}
  let hits=res.filter((r,i)=>r==last[i].pick).length;
  let draws=res.filter(r=>r=="X").length, pickedDraws=last.filter(r=>r.pick=="X").length;
  document.getElementById('score').innerHTML=`<b>${{hits}}/${{res.length}} = ${{(hits/res.length*100).toFixed(0)}}%</b><br>Real draws: ${{draws}} | Picked: ${{pickedDraws}} X<br>Missed draws: ${{res.map((r,i)=>r=="X"&&last[i].pick!="X"?`Game ${{i+1}} `:``).join("")||"none"}}`;
  let log=JSON.parse(localStorage.getItem("v4log")||"[]");
  let today=new Date().toISOString().slice(0,10);
  let sig=res.join(",");
  if(!log.some(l=>l.date===today && l.sig===sig)){{ log.push({{date:today, sig:sig, score:hits+"/"+res.length, draws:draws, pickedX:pickedDraws}}); localStorage.setItem("v4log",JSON.stringify(log)); }}
  document.getElementById('log').innerText="Log: "+log.map(l=>`${{l.date}} ${{l.score}}`).join(" | ");
}}
function clearLog(){{ localStorage.removeItem("v4log"); document.getElementById('log').innerText="Log cleared."; }}
renderRows(); run();
</script></body></html>"""
    resolved = app_path(out_path)
    with open(resolved, "w", encoding="utf-8") as f:
        f.write(doc)
    return resolved


# ================= PORTFOLIO: SECTOR + WALK-FORWARD =================
class SectorRiskEngine:
    def __init__(self, active_trades=None, sector_map=None):
        self.trades = list(active_trades or [])
        self.sector_map = {**DEFAULT_SECTORS, **(sector_map or {})}

    def get_sector(self, ticker, explicit_sector=None):
        if explicit_sector:
            return explicit_sector
        return self.sector_map.get(ticker, "Other")

    def validate_allocation(self, new_ticker, new_sector=None, sector_drawdown_pct=0.0):
        dd = abs(float(sector_drawdown_pct))
        sector = self.get_sector(new_ticker, new_sector)
        if len(self.trades) >= MAX_CONCURRENT_TRADES:
            return {"allowed": False, "kelly_mult": 0.0, "sector": sector, "reason": f"Max concurrent {MAX_CONCURRENT_TRADES} reached"}
        sector_count = sum(1 for t in self.trades if self.get_sector(t.get("ticker", ""), t.get("sector")) == sector)
        if sector_count >= MAX_PER_SECTOR:
            return {"allowed": False, "kelly_mult": 0.0, "sector": sector, "reason": f"Sector limit {MAX_PER_SECTOR} reached for {sector}"}
        if dd >= 8.0:
            return {"allowed": False, "kelly_mult": 0.0, "sector": sector, "reason": f"Sector {sector} drawdown {dd:.1f}% >= 8% - circuit breaker"}
        kelly_mult = 0.5 if dd >= 4.0 else 1.0
        reason = "Allocation permitted" if kelly_mult == 1.0 else f"Sector drawdown {dd:.1f}% - half Kelly"
        return {"allowed": True, "kelly_mult": kelly_mult, "sector": sector, "reason": reason}


class WalkForwardValidator:
    def __init__(self, records):
        self.records = list(records or [])

    def evaluate_rolling(self, train_window=180, test_window=30, min_prob=MIN_PROB):
        n = len(self.records)
        if n < train_window + test_window:
            return {"status": "INSUFFICIENT_DATA", "available": n, "required": train_window + test_window}
        splits = []
        total_trades = total_wins = 0
        total_net = 0.0
        total_brier = 0.0
        total_brier_n = 0
        for start in range(0, n - train_window - test_window + 1, test_window):
            train = self.records[start:start + train_window]
            test = self.records[start + train_window:start + train_window + test_window]
            train_probs = [float(r.get("prob", r.get("raw_prob", 0.5))) for r in train]
            train_wins = [1.0 if parse_win(r.get("win", r.get("won", False))) else 0.0 for r in train]
            calib_offset = mean(train_probs) - mean(train_wins) if train else 0.0
            taken = []
            for r in test:
                raw_p = float(r.get("prob", r.get("raw_prob", 0.5)))
                adj_p = raw_p - calib_offset
                if adj_p >= min_prob:
                    won = parse_win(r.get("win", r.get("won", False)))
                    raw_net = r.get("net")
                    net = float(raw_net) if raw_net is not None else (1.0 if won else -1.0)
                    taken.append((won, net))
                    total_brier += (adj_p - (1.0 if won else 0.0)) ** 2
                    total_brier_n += 1
            win_rate = (sum(1 for w, _ in taken if w) / len(taken)) if taken else 0.0
            split_net = sum(net for _, net in taken)
            total_trades += len(taken)
            total_wins += sum(1 for w, _ in taken if w)
            total_net += split_net
            splits.append({
                "split_index": len(splits) + 1,
                "calib_offset": round(calib_offset, 4),
                "trades_taken": len(taken),
                "oos_win_rate": round(win_rate, 4),
                "oos_net": round(split_net, 3),
            })
        overall_wr = (total_wins / total_trades) if total_trades else 0.0
        return {
            "status": "OK", "total_splits": len(splits), "total_oos_trades": total_trades,
            "overall_oos_win_rate": round(overall_wr, 4), "overall_oos_net": round(total_net, 3),
            "oos_brier": round(total_brier / total_brier_n, 4) if total_brier_n else None,
            "in_target_bracket": 0.57 <= overall_wr <= 0.65, "splits": splits,
        }


# ================= NSE: UNIFIED QUANT =================
class UnifiedQuantModel:
    def __init__(self, journal_path="journal_v41.json", experience_path="experience.json", active_trades=None):
        self.journal_path = journal_path
        self.journal = load_json(journal_path, [])
        self.learner = SelfLearningEngine(experience_path=experience_path, min_prob=MIN_PROB, save_on_init=False)
        self.sector_engine = SectorRiskEngine(active_trades=active_trades)
        self.rules_frozen = True

    @staticmethod
    def _normalize_pct(val, name="pct"):
        v = float(val)
        if 0.0 < abs(v) < 0.5:
            return round(v * 100.0, 4), f"Auto-scaled {name} {v} -> {v * 100.0:.2f}%"
        return v, None

    def _empirical_journal_bins(self, min_samples=12):
        if not self.journal:
            return {}
        bins = {"0.00-0.57": [], "0.57-0.63": [], "0.63-0.70": [], "0.70-0.80": [], "0.80-1.00": []}
        for entry in self.journal:
            if not isinstance(entry, dict):
                continue
            rp = entry.get("raw_prob", entry.get("prob", entry.get("p")))
            won_raw = entry.get("won", entry.get("win", entry.get("hit")))
            if rp is None or won_raw is None:
                continue
            rp = float(rp)
            won = 1.0 if parse_win(won_raw) else 0.0
            for b in bins:
                lo, hi = map(float, b.split("-"))
                if lo <= rp < hi or (hi == 1.0 and rp >= 1.0):
                    bins[b].append(won)
                    break
        result = {}
        for b, outcomes in bins.items():
            if len(outcomes) >= min_samples:
                result[b] = (sum(outcomes) + 1.0) / (len(outcomes) + 2.0)
        return result

    def calibrate(self, raw_prob, ticker=None, bucket_stats=None):
        raw_prob = float(raw_prob)
        penalty = self.learner.get_ticker_penalty(ticker) if ticker else 0.0
        active_stats = bucket_stats if bucket_stats is not None else self._empirical_journal_bins()
        if active_stats:
            for bucket, actual in active_stats.items():
                try:
                    lo, hi = map(float, bucket.split("-"))
                    if lo <= raw_prob < hi or (hi == 1.0 and raw_prob >= 1.0):
                        cal = clamp_prob(float(actual) - penalty)
                        return round(cal, 4), f"Empirical bucket {bucket} ({actual:.3f}) - pen {penalty:.3f}"
                except Exception:
                    continue
        offset = self.learner.calibration_offset if len(self.learner.experience) >= 20 else abs(float(SUN.get("calib", 0.06)))
        cal = clamp_prob(raw_prob - offset - penalty)
        return round(cal, 4), f"Raw {raw_prob:.3f} - offset {offset:.3f} - pen {penalty:.3f}"

    def bagged_prob(self, probs_5):
        if not probs_5:
            return {"prob": MIN_PROB, "std": 0.0, "decision": "OK", "conviction": 0.0, "reason": "No bagging data"}
        arr = [float(x) for x in probs_5]
        m = mean(arr)
        s = stdev(arr)
        if s > 0.08:
            return {"prob": round(m, 4), "std": round(s, 4), "decision": "LOW_CONVICTION", "conviction": 0.0, "reason": f"Bagged std {s:.3f} > 0.08 - disagree"}
        conviction = max(0.0, 1.0 - s / 0.08)
        return {"prob": round(m, 4), "std": round(s, 4), "decision": "OK", "conviction": round(conviction, 3), "reason": f"Bagged mean {m:.3f} std {s:.3f}"}

    def broker_by_ticker(self, ticker):
        if ticker in FOREIGN:
            return {"broker": "Broker A", "fee_pct": 0.36, "slip": 0.05}
        if ticker in LOCAL:
            return {"broker": "Broker B", "fee_pct": 0.48, "slip": 0.15}
        return {"broker": "Standard", "fee_pct": 0.48, "slip": 0.10}

    def effective_fee(self, ticker, amount_kes, fee_pct=None):
        b = self.broker_by_ticker(ticker)
        pct = fee_pct if fee_pct is not None else b["fee_pct"]
        total_pct = pct + b["slip"]
        amt = max(1.0, float(amount_kes))
        fee = amt * total_pct / 100.0
        fee = max(fee, 100.0)
        return {"fee_kes": round(fee, 2), "fee_pct": round(fee / amt * 100.0, 3), "broker": b["broker"]}

    def ev_rank(self, candidates, amount_kes=100000):
        ranked = []
        amt = max(1.0, float(amount_kes))
        for c in candidates:
            p = float(c.get("prob", 0.5))
            tp, _ = self._normalize_pct(c.get("tp_pct", 5.0), "tp_pct")
            sl, _ = self._normalize_pct(c.get("sl_pct", 3.0), "sl_pct")
            fee_info = self.effective_fee(c.get("ticker", ""), amt)
            fee_pct = fee_info["fee_kes"] / amt * 100.0
            gross_ev = p * tp - (1 - p) * sl
            net_ev = gross_ev - fee_pct
            cost_pct = fee_pct + sl
            ev_to_cost = (net_ev / cost_pct) if cost_pct > 0 else 0.0
            ranked.append({
                "ticker": c.get("ticker", ""), "prob": p, "gross_ev": round(gross_ev, 3),
                "net_ev": round(net_ev, 3), "fee_pct": round(fee_pct, 3),
                "ev_to_cost": round(ev_to_cost, 2),
                "pass": net_ev > 0 and ev_to_cost >= MIN_EV_TO_COST_MULT,
            })
        ranked.sort(key=lambda x: x["net_ev"], reverse=True)
        return ranked

    def risk_of_ruin(self, win_prob, win_pct, loss_pct, bankroll, risk_pct, target_drawdown=0.25, sims=2000, seed=42):
        p = float(win_prob)
        q = 1.0 - p
        if bankroll <= 0 or risk_pct <= 0:
            return {"analytical": 1.0, "mc_ruin_25pct": 1.0, "sims": sims}
        if p <= 0.5:
            analytical = 1.0
        else:
            f = risk_pct / 100.0
            w = win_pct / 100.0
            l = loss_pct / 100.0
            mu = p * f * w - q * f * l
            var = p * ((f * w) ** 2) + q * ((f * l) ** 2)
            dd = max(0.01, min(0.99, float(target_drawdown)))
            analytical = math.exp(-2.0 * mu * dd / (var + 1e-12)) if mu > 0 else 1.0
            analytical = max(0.0, min(1.0, analytical))
        ruin = 0
        rng = random.Random(seed)
        for _ in range(sims):
            bal = bankroll
            for _ in range(200):
                stake = bal * risk_pct / 100.0
                if rng.random() < p:
                    bal += stake * win_pct / 100.0
                else:
                    bal -= stake * loss_pct / 100.0
                if bal <= bankroll * (1.0 - target_drawdown) or bal <= 0:
                    ruin += 1
                    break
        return {"analytical": round(analytical, 4), "mc_ruin_25pct": round(ruin / sims, 4), "sims": sims}

    def size_with_ruin(self, prob, tp_pct, sl_pct, bankroll, ruin_max=0.02, fee_pct=0.0):
        p = float(prob)
        q = 1.0 - p
        tp, _ = self._normalize_pct(tp_pct, "tp_pct")
        sl, _ = self._normalize_pct(sl_pct, "sl_pct")
        net_tp = max(0.01, tp - float(fee_pct))
        net_sl = max(0.01, sl + float(fee_pct))
        b = net_tp / net_sl
        kelly = (p * b - q) / b if b else 0.0
        kelly = max(0.0, min(MAX_KELLY, kelly))
        stake_pct = kelly * 0.5
        ruin = self.risk_of_ruin(p, net_tp, net_sl, bankroll, stake_pct * 100.0, sims=500)
        if ruin["mc_ruin_25pct"] > ruin_max:
            stake_pct *= 0.5
        return {"kelly": round(kelly, 4), "stake_pct": round(stake_pct, 4), "stake_kes": round(bankroll * stake_pct, 2), "ruin": ruin}

    def capital_stack(self, total_kes, unsettled_kes=0.0):
        kra_reserve = total_kes * 0.15
        tbills = total_kes * 0.20
        available = total_kes - unsettled_kes - kra_reserve - tbills
        return {
            "total": round(total_kes, 2), "unsettled_T2": round(unsettled_kes, 2),
            "kra_reserve_15pct": round(kra_reserve, 2), "tbills_core_20pct": round(tbills, 2),
            "available_to_trade": round(max(0.0, available), 2),
            "tbill_daily_kes": round(tbills * T_BILL_DAILY_PCT / 100.0, 2),
        }

    def halt_check(self, ticker, halted=False, suspended=False):
        if halted or suspended:
            return {"block": True, "reason": f"{ticker} halted/suspended"}
        return {"block": False, "reason": "No halt"}

    def leakage_audit(self, ticker, price_before_news_pct=0.0):
        if abs(price_before_news_pct) > 5.0:
            return {"block": True, "reason": f"Leakage? {price_before_news_pct:+.1f}% pre-news move"}
        return {"block": False, "reason": "No leakage signal"}

    def weekend_gap(self, is_friday=False, gap_risk_pct=0.0):
        if is_friday and gap_risk_pct > 3.0:
            return {"kelly_mult": 0.5, "reason": "Friday + gap risk >3% - half Kelly"}
        return {"kelly_mult": 1.0, "reason": "No weekend gap penalty"}

    def cbk_calendar(self, is_cbk_day=False, is_rate_cut=False):
        if is_cbk_day:
            if is_rate_cut:
                return {"kelly_mult": 1.2, "reason": "CBK rate cut - Kelly x1.2"}
            return {"kelly_mult": 0.6, "reason": "CBK day - Kelly x0.6"}
        return {"kelly_mult": 1.0, "reason": "No CBK day"}

    def earnings_gap_skip(self, days_to_earnings=999):
        if days_to_earnings <= 2:
            return {"skip": True, "reason": f"Earnings in {days_to_earnings}d - skip"}
        return {"skip": False, "reason": "No earnings gap"}

    def can_change_rule(self, rule_name, today=None):
        today = today or date.today()
        try:
            freeze = date.fromisoformat(FREEZE_UNTIL)
        except Exception:
            freeze = date(2027, 11, 12)
        tiers = {
            "MIN_PROB": "1_6M", "RISK_OFF_MIN_PROB": "1_6M", "MAX_KELLY": "1_6M",
            "FREEZE_UNTIL": "1_6M", "MIN_EV_TO_COST_MULT": "1_6M",
            "MAX_CONCURRENT_TRADES": "1_6M", "MAX_PER_SECTOR": "1_6M",
            "MIN_TRADE_KES": "2_1M", "T_BILL_DAILY_PCT": "2_1M", "DEFAULT_SECTORS": "2_1M",
            "SUN": "3_1W", "MEGA_17": "3_1W",
        }
        tier = tiers.get(rule_name, "1_6M")
        if tier == "1_6M":
            if self.rules_frozen and today < freeze:
                return {"allowed": False, "reason": f"{rule_name} Tier 1, FREEZE until {FREEZE_UNTIL}"}
            return {"allowed": True, "reason": f"{rule_name} Tier 1 - freeze expired"}
        if tier == "2_1M":
            if today.day == 1:
                return {"allowed": True, "reason": f"{rule_name} Tier 2, 1M - today is 1st"}
            return {"allowed": False, "reason": f"{rule_name} Tier 2 - wait until 1st"}
        if tier == "3_1W":
            if today.weekday() == 6:
                return {"allowed": True, "reason": f"{rule_name} Tier 3, 1W - Sunday update allowed"}
            return {"allowed": False, "reason": f"{rule_name} Tier 3 - update Sunday only"}
        return {"allowed": False, "reason": "Unknown tier"}

    def eurobond_check(self, chg_pct, yld):
        if yld > 10.5:
            return {"adj_prob": -0.05, "adj_kelly": 0.0, "block": True, "reason": f"Eurobond {yld}% >10.5% - block"}
        if yld > 9.5:
            return {"adj_prob": -0.01, "adj_kelly": 0.7, "block": False, "reason": f"Eurobond {yld}% elevated - Kelly x0.7"}
        return {"adj_prob": 0.0, "adj_kelly": 1.0, "block": False, "reason": f"Eurobond {yld}% normal"}

    def evaluate_trade(
        self, ticker, probs_5, tp_pct, sl_pct, total_kes,
        unsettled_kes=0.0, eurobond_yld=9.0, eurobond_chg=0.0,
        halted=False, suspended=False, pre_news_move_pct=0.0,
        days_to_earnings=999, is_friday=False, gap_risk_pct=0.0,
        is_cbk_day=False, is_rate_cut=False, sector_drawdown_pct=0.0,
    ):
        warnings = []
        tp_norm, w1 = self._normalize_pct(tp_pct, "tp_pct")
        sl_norm, w2 = self._normalize_pct(sl_pct, "sl_pct")
        if w1:
            warnings.append(w1)
        if w2:
            warnings.append(w2)

        cap = self.capital_stack(total_kes, unsettled_kes=unsettled_kes)
        avail = cap["available_to_trade"]
        if avail < MIN_TRADE_KES:
            return {"execute": False, "ticker": ticker, "reason": f"Available capital KES {avail:.0f} < min {MIN_TRADE_KES}", "capital": cap, "warnings": warnings}

        for chk in (
            self.halt_check(ticker, halted=halted, suspended=suspended),
            self.leakage_audit(ticker, price_before_news_pct=pre_news_move_pct),
        ):
            if chk["block"]:
                return {"execute": False, "ticker": ticker, "reason": chk["reason"], "capital": cap, "warnings": warnings}

        earn = self.earnings_gap_skip(days_to_earnings=days_to_earnings)
        if earn["skip"]:
            return {"execute": False, "ticker": ticker, "reason": earn["reason"], "capital": cap, "warnings": warnings}

        eb = self.eurobond_check(eurobond_chg, eurobond_yld)
        if eb["block"]:
            return {"execute": False, "ticker": ticker, "reason": eb["reason"], "capital": cap, "warnings": warnings}

        sec = self.sector_engine.validate_allocation(ticker, sector_drawdown_pct=sector_drawdown_pct)
        if not sec["allowed"]:
            return {"execute": False, "ticker": ticker, "reason": sec["reason"], "capital": cap, "warnings": warnings}

        bag = self.bagged_prob(probs_5)
        if bag["decision"] != "OK":
            return {"execute": False, "ticker": ticker, "reason": bag["reason"], "bagged": bag, "capital": cap, "warnings": warnings}

        cal_prob, cal_note = self.calibrate(bag["prob"], ticker=ticker)
        adj_prob = clamp_prob(cal_prob + eb["adj_prob"])
        min_req = RISK_OFF_MIN_PROB if eurobond_yld > 9.5 else self.learner.min_prob
        if adj_prob < min_req:
            return {
                "execute": False, "ticker": ticker,
                "reason": f"Calibrated prob {adj_prob:.3f} < min {min_req:.3f}",
                "cal_prob": adj_prob, "cal_note": cal_note, "capital": cap, "warnings": warnings,
            }

        est_fee = self.effective_fee(ticker, max(MIN_TRADE_KES, avail * MAX_KELLY * 0.5))["fee_pct"]
        sizing = self.size_with_ruin(adj_prob, tp_norm, sl_norm, avail, fee_pct=est_fee)
        wk = self.weekend_gap(is_friday=is_friday, gap_risk_pct=gap_risk_pct)
        cbk = self.cbk_calendar(is_cbk_day=is_cbk_day, is_rate_cut=is_rate_cut)
        mult = sec["kelly_mult"] * eb["adj_kelly"] * wk["kelly_mult"] * cbk["kelly_mult"] * max(0.5, bag["conviction"])
        final_stake_kes = round(min(avail, sizing["stake_kes"] * mult), 2)

        eval_amt = max(1000.0, final_stake_kes)
        ev = self.ev_rank([{"ticker": ticker, "prob": adj_prob, "tp_pct": tp_norm, "sl_pct": sl_norm}], amount_kes=eval_amt)[0]

        if final_stake_kes < MIN_TRADE_KES:
            return {
                "execute": False, "ticker": ticker,
                "reason": f"Stake KES {final_stake_kes:.0f} < min trade {MIN_TRADE_KES}",
                "ev": ev, "capital": cap, "warnings": warnings,
            }
        if not ev["pass"]:
            return {
                "execute": False, "ticker": ticker,
                "reason": f"EV/cost {ev['ev_to_cost']} < {MIN_EV_TO_COST_MULT} or negative net_ev ({ev['net_ev']}%)",
                "ev": ev, "capital": cap, "warnings": warnings,
            }

        return {
            "execute": True, "ticker": ticker, "sector": sec["sector"],
            "prob": adj_prob, "cal_note": cal_note, "stake_kes": final_stake_kes,
            "kelly_mult": round(mult, 4), "ev": ev, "sizing": sizing, "capital": cap, "warnings": warnings,
        }

    def evaluate_equity_ui(self, ticker, entry, stop, target=134.0, raw_prob=0.69, total_kes=1500000.0, unsettled_kes=50000.0, eurobond_yld=9.0):
        entry = float(entry)
        stop = float(stop)
        target = float(target)
        if entry <= 0 or stop <= 0 or target <= 0:
            raise ValueError("entry, stop and target prices must all be greater than 0")
        if stop >= entry:
            raise ValueError("stop price must be BELOW the entry price for a long trade")
        if target <= entry:
            raise ValueError("target price must be ABOVE the entry price for a long trade")
        tp_pct = ((target - entry) / entry) * 100.0
        sl_pct = ((entry - stop) / entry) * 100.0
        res = self.evaluate_trade(
            ticker=ticker,
            probs_5=[raw_prob] * 5,
            tp_pct=tp_pct,
            sl_pct=sl_pct,
            total_kes=total_kes,
            unsettled_kes=unsettled_kes,
            eurobond_yld=eurobond_yld,
        )
        cal_prob, cal_note = self.calibrate(raw_prob, ticker=ticker)
        cap = self.capital_stack(total_kes, unsettled_kes)
        avail = cap["available_to_trade"]
        fee_pct = self.effective_fee(ticker, max(MIN_TRADE_KES, avail * MAX_KELLY * 0.5))["fee_pct"]
        gross_ev = cal_prob * tp_pct - (1.0 - cal_prob) * sl_pct
        net_ev = gross_ev - fee_pct
        ev_to_cost = net_ev / max(0.01, fee_pct)
        sizing = self.size_with_ruin(cal_prob, tp_pct, sl_pct, avail, fee_pct=fee_pct)
        return {
            "ticker": ticker,
            "entry": round(entry, 2),
            "stop": round(stop, 2),
            "target": round(target, 2),
            "tp_pct": round(tp_pct, 2),
            "sl_pct": round(sl_pct, 2),
            "raw_prob": round(float(raw_prob), 4),
            "cal_prob": round(cal_prob, 4),
            "cal_note": cal_note,
            "gross_ev_pct": round(gross_ev, 2),
            "net_ev_pct": round(net_ev, 2),
            "fee_pct": round(fee_pct, 3),
            "ev_to_cost": round(ev_to_cost, 1),
            "kelly_pct": round(sizing["kelly"] * 100.0, 2),
            "stake_kes": res.get("stake_kes", sizing["stake_kes"]),
            "execute": bool(res.get("execute", False)),
            "reason": res.get("reason", "OK" if res.get("execute") else "HOLD"),
            "capital": cap,
        }


# ================= PART 2: QUANT CALIBRATION UNIFIED v5.1 =================
VERIFIED_SOURCES = ("video", "official", "fotmob", "sofascore", "flashscore", "fbref")

CANONICAL_RULES = (
    "Rule1_derby",
    "Rule2_FIXED",
    "Rule2_TRAP",
    "Rule3_low_goals",
    "Rule4_home_attack",
    "Rule5_away_attack",
    "Rule7_away_upset",
    "Default_home",
)

RULE_ALIASES = {
    **RULE_TO_CANONICAL,
    "Rule1 derby": "Rule1_derby",
    "Rule2_FIXED": "Rule2_FIXED",
    "Rule2_TRAP": "Rule2_TRAP",
    "Rule3_low_goals": "Rule3_low_goals",
    "Rule4_home_attack": "Rule4_home_attack",
    "Rule5_away_attack": "Rule5_away_attack",
    "Rule7_away_upset": "Rule7_away_upset",
    "Default_home": "Default_home",
}

DATASET_V472 = [
    {
        "id": "MEGA17_OLD",
        "date": "2026-11-23",
        "source": "video",
        "pred": ["1", "X", "1", "2", "1", "1", "1", "1", "X", "1", "1", "2", "2", "2", "1", "X", "1"],
        "actual": ["1", "X", "2", "2", "1", "1", "1", "1", "2", "1", "X", "2", "2", "2", "2", "X", "1"],
        "miss_rule": {
            3: "Rule2_no_goals_filter",
            9: "Rule7_missed",
            11: "Rule3_low_goals",
            15: "Rule7_missed",
        },
    },
    {
        "id": "PRO13_24NOV",
        "date": "2026-11-25",
        "source": "video",
        "pred": None,
        "actual": ["X", "1", "X", "X", "2", "2", "X", "2", "2", "2", "X", "X", "1"],
        "note": "Draw-heavy: X 6/13 = 46%. Base-rate only, no accuracy.",
    },
    {
        "id": "MEGA17_SZB7A5",
        "date": "2026-12-04",
        "source": "video",
        "pred": None,
        "actual": None,
        "note": "Dead ticket SZB7A5 (Jackpot 211, KES 99 -> 141.21M): 5/16 correct, 1 postponed; 11 Away, 6 Home, 0 Draw vs 5 Home, 7 Draw, 3 Away, 1 Postponed. Lesson: enforce >=5 Draws.",
    },
]

FIXTURES_PRO13 = [
    ("Sheffield Utd", "Southampton", 2.55, 3.50, 2.70, "X"),
    ("Charlton", "Lincoln", 2.70, 3.30, 2.65, "X"),
    ("Bristol City", "Wrexham", 2.45, 3.30, 2.95, "2"),
    ("Stevenage", "Sheffield Wed", 2.80, 3.35, 2.35, "1"),
    ("Feyenoord", "FC Porto", 2.85, 3.75, 2.36, "2"),
    ("Slavia Prague", "Villarreal", 3.20, 3.80, 2.15, "X"),
    ("Pisa", "Modena", 2.32, 3.25, 2.85, "2"),
    ("Padova", "Sampdoria", 2.70, 3.05, 2.60, "X"),
    ("Watford", "Blackburn", 2.50, 3.45, 2.80, "2"),
    ("Burnley", "Birmingham", 2.60, 3.70, 2.55, "2"),
    ("Sporting Lisbon", "Man Utd", 2.48, 3.75, 2.70, "1"),
    ("Shakhtar Donetsk", "Fenerbahce", 2.70, 3.55, 2.60, "X"),
    ("Stoke City", "Millwall", 2.22, 3.45, 3.25, "1"),
]
CODE_PRO13 = ["X", "X", "2", "1", "2", "X", "2", "X", "2", "2", "1", "X", "1"]
DOUBLES_PRO13 = {1: ["X", "2"], 13: ["1", "X"]}

FBREF_URLS = {k: v[1] for k, v in FBREF_LEAGUES.items()}


def normalize_rule_name(rule):
    r = str(rule or "Default_home").strip()
    return RULE_ALIASES.get(r, r)


def backtest_jackpot(preds, actuals, source, probs=None, feats_dict=None, cal_log_path=None):
    if hasattr(preds, "pick_all"):
        return backtest_jackpot_from_picker(preds, actuals, source, probs, feats_dict=feats_dict, cal_log_path=cal_log_path)

    if source not in VERIFIED_SOURCES:
        raise ValueError(f"UNVERIFIED actuals source {source!r} - REJECT")
    if len(preds) != len(actuals):
        raise ValueError(f"pred ({len(preds)}) / actual ({len(actuals)}) length mismatch")
    if not preds:
        raise ValueError("Empty prediction list")

    idx = {"1": 0, "X": 1, "2": 2}
    hits = sum(1 for p, a in zip(preds, actuals) if p == a)
    misses = [i + 1 for i, (p, a) in enumerate(zip(preds, actuals)) if p != a]
    brier_avg = None
    if probs:
        brier_avg = round(sum(brier(p, idx[a]) for p, a in zip(probs, actuals) if a in idx) / len(actuals), 4)
    per_class = {}
    for c in ["1", "X", "2"]:
        tp = sum(1 for p, a in zip(preds, actuals) if p == c and a == c)
        per_class[c] = {
            "pred": preds.count(c),
            "actual": actuals.count(c),
            "correct": tp,
            "precision": round(tp / preds.count(c), 3) if preds.count(c) else 0.0,
            "recall": round(tp / actuals.count(c), 3) if actuals.count(c) else 0.0,
        }
    baselines = {c: actuals.count(c) for c in ["1", "X", "2"]}
    n = len(preds)
    max2, minX = (6, 5) if n == 17 else (5, 3)
    guardrail_ok = preds.count("2") <= max2 and preds.count("X") >= minX
    result = {
        "hits": hits,
        "n": n,
        "accuracy": round(hits / n, 4),
        "misses": misses,
        "brier": brier_avg,
        "per_class": per_class,
        "baselines": baselines,
        "beats_baseline_by": hits - max(baselines.values()),
        "guardrail_ok": guardrail_ok,
        "source": source,
    }
    if probs:
        try:
            log_calibration(actuals, {"v51": probs}, path=cal_log_path or "calibration.json")
        except Exception:
            pass
    return result


def backtest_jackpot_from_picker(picker, fixtures, actuals, source, feats_dict=None, cal_log_path=None):
    if len(fixtures) != len(actuals):
        raise ValueError(f"fixtures ({len(fixtures)}) / actuals ({len(actuals)}) length mismatch")
    slip = picker.pick_all(fixtures, feats_dict=feats_dict)
    preds = list(slip["code"])
    probs = []
    for idx, g in enumerate(fixtures):
        gid = g.get("id", idx) if isinstance(g, dict) else idx
        info = slip["details"][gid]
        probs.append([info["p1"], info["px"], info["p2"]])
    return backtest_jackpot(preds, actuals, source, probs=probs, cal_log_path=cal_log_path)


class UnifiedCalibrationEngine:
    DEFAULT_CONF = {
        "HIGH": {"claimed": 0.75, "calibrated": 0.75, "n": 0, "hits": 0},
        "MEDIUM": {"claimed": 0.60, "calibrated": 0.60, "n": 0, "hits": 0},
        "LOW": {"claimed": 0.50, "calibrated": 0.50, "n": 0, "hits": 0},
    }

    def __init__(self, path="sports_calibration.json"):
        self.path = path
        raw = load_json(path, None)
        if isinstance(raw, dict) and "conf" in raw:
            self.conf = raw.get("conf") or json.loads(json.dumps(self.DEFAULT_CONF))
            self.rule_weights = dict(raw.get("rule_weights") or {})
            self.processed_ids = set(raw.get("processed_ids") or [])
            self.jackpot_count = int(raw.get("jackpot_count", 0))
            self.history = list(raw.get("history") or [])
        elif isinstance(raw, dict) and "HIGH" in raw:
            self.conf = raw
            self.rule_weights = {}
            self.processed_ids = set()
            self.jackpot_count = 0
            self.history = []
        else:
            self.conf = json.loads(json.dumps(self.DEFAULT_CONF))
            self.rule_weights = {}
            self.processed_ids = set()
            self.jackpot_count = 0
            self.history = []

        for k in CANONICAL_RULES:
            self.rule_weights.setdefault(k, 1.0)

    def bucket(self, confidence):
        if isinstance(confidence, str):
            u = confidence.strip().upper()
            if u in ("HIGH", "MEDIUM", "LOW"):
                return u
            confidence = float(confidence)
        val = float(confidence)
        if val >= 0.60:
            return "HIGH"
        if val >= 0.50:
            return "MEDIUM"
        return "LOW"

    def _save(self):
        return save_json_atomic(
            self.path,
            {
                "version": __VERSION__,
                "conf": self.conf,
                "rule_weights": self.rule_weights,
                "processed_ids": sorted(self.processed_ids),
                "jackpot_count": self.jackpot_count,
                "history": self.history[-500:],
            },
        )

    def calibrate_games(self, games, source, jackpot_id=None, persist=True):
        if source not in VERIFIED_SOURCES:
            raise ValueError(f"REJECT {jackpot_id or 'live_batch'}: unverified source {source!r}")

        norm_items = []
        for item in games:
            if len(item) == 4:
                p, a, c, r = item
                item_src = source
            elif len(item) == 5:
                p, a, c, r, item_src = item
                if item_src not in VERIFIED_SOURCES:
                    continue
            else:
                raise ValueError(f"Expected 4- or 5-tuple in calibrate_games, got len={len(item)}")
            norm_items.append((str(p).strip(), str(a).strip(), c, normalize_rule_name(r), item_src))

        if not norm_items:
            return {"skipped": True, "reason": "No verified items to calibrate"}

        if jackpot_id:
            dedup_key = f"jackpot:{jackpot_id}"
        else:
            fp_raw = json.dumps([(p, a, str(c), r) for p, a, c, r, _ in norm_items], sort_keys=True)
            dedup_key = "live:" + hashlib.sha256(f"{source}|{fp_raw}".encode()).hexdigest()[:16]

        if dedup_key in self.processed_ids:
            return {"skipped": True, "reason": f"{jackpot_id or dedup_key} already processed"}

        batch_hits = 0
        for p, a, c, r, _isrc in norm_items:
            b = self.bucket(c)
            hit = 1 if p == a else 0
            batch_hits += hit
            s = self.conf[b]
            alpha = 0.30 if s["n"] >= 5 else 0.15
            s["calibrated"] = round(s["calibrated"] + alpha * (hit - s["calibrated"]), 3)
            s["n"] += 1
            s["hits"] += hit
            self.rule_weights.setdefault(r, 1.0)
            delta = 0.05 if hit else -0.08
            self.rule_weights[r] = round(max(0.5, min(1.5, self.rule_weights[r] + delta)), 3)

        self.processed_ids.add(dedup_key)
        if jackpot_id:
            self.jackpot_count += 1
        self.history.append({
            "key": dedup_key,
            "source": source,
            "hits": batch_hits,
            "n": len(norm_items),
        })
        if persist:
            self._save()

        return {
            "skipped": False,
            "key": dedup_key,
            "hits": batch_hits,
            "n": len(norm_items),
            "conf": self.conf,
            "rule_weights": self.rule_weights,
            "jackpot_count": self.jackpot_count,
        }

    def calibrate(self, results, source="video", persist=True):
        return self.calibrate_games(results, source=source, jackpot_id=None, persist=persist)

    def summary_dict(self):
        conf_out = {}
        for k, s in self.conf.items():
            obs = round(s["hits"] / s["n"], 3) if s["n"] else None
            conf_out[k] = {**s, "observed": obs}
        return {
            "version": __VERSION__,
            "jackpot_count": self.jackpot_count,
            "conf": conf_out,
            "rule_weights": dict(self.rule_weights),
        }

    def report(self):
        lines = []
        for k, s in self.conf.items():
            obs = round(s["hits"] / s["n"], 3) if s["n"] else None
            lines.append(f"{k}: n={s['n']} observed={obs} claimed={s['claimed']} calibrated={s['calibrated']}")
        lines.append(f"Rule weights: {self.rule_weights}")
        return "\n".join(lines)


SportsCalibrationEngine = UnifiedCalibrationEngine


def apply_flashscore_to_hx_ax(hx, ax, feats, breakdown):
    if feats.get("flashscore_hx") is not None and feats.get("flashscore_ax") is not None:
        fhx = float(feats["flashscore_hx"])
        fax = float(feats["flashscore_ax"])
        hx = round(hx * 0.80 + fhx * 0.20, 3)
        ax = round(ax * 0.80 + fax * 0.20, 3)
        breakdown["flashscore"] = {"hx": fhx, "ax": fax, "weight": 0.20}
    return hx, ax


def fetch_fbref_league(provider, league="EPL"):
    prov = provider if provider is not None else AutoXGProvider(allow_network=False)
    return prov.fetch_fbref_league(league)


def apply_fbref_to_hx_ax(provider, home, away, feats, game, found, breakdown):
    prov = provider if provider is not None else AutoXGProvider(allow_network=False)
    league = feats.get("league_hint", game.get("league", "EPL"))
    res = prov._from_fbref(_norm_team(home), _norm_team(away), league)
    if res:
        fb_hx, fb_ax, w = res
        found.append(("fbref", fb_hx, fb_ax, w))
        breakdown["fbref"] = {"hx": fb_hx, "ax": fb_ax, "weight": w}
    return found, breakdown


def attach_v51_to_auto_xg_provider():
    AutoXGProvider.fetch_fbref_league_v51 = fetch_fbref_league
    AutoXGProvider.apply_fbref_to_hx_ax = apply_fbref_to_hx_ax
    return True


def _remove_app_file(name):
    """Best-effort delete of a file stored under DATA_DIR."""
    try:
        rp = app_path(name)
        if os.path.exists(rp):
            os.remove(rp)
    except Exception as exc:
        _record_io_error(f"remove({name})", exc)


def verify_v51(tmp_cal_path="sports_calibration_verify.json"):
    # Start from a clean slate: a previously aborted run used to leave a tripped breaker on disk
    # and make every later self-test fail.
    for _fn in ("cb_verify.json", "br_verify.json", tmp_cal_path):
        _remove_app_file(_fn)
    try:
        return _verify_v51_impl(tmp_cal_path)
    finally:
        for _fn in ("cb_verify.json", "br_verify.json", tmp_cal_path):
            _remove_app_file(_fn)


def _verify_v51_impl(tmp_cal_path="sports_calibration_verify.json"):
    assert FOTMOB_SOFASCORE_LOCK
    assert len(LOCKED_MEGA_17) == 17 and LOCKED_MEGA_17.count("X") >= 5
    assert [f[5] for f in FIXTURES_PRO13] == CODE_PRO13
    assert (CODE_PRO13.count("1"), CODE_PRO13.count("X"), CODE_PRO13.count("2")) == (3, 5, 5)
    assert v471_predict(2, 1.6, 1.0, False, 2.6, 5)[0] == "1"
    assert v471_predict(2, 1.0, 1.0, False, 2.6, 5)[0] == "X"
    assert v471_predict(0, 1.0, 2.2, False, 2.6, 5)[0] == "X"

    r = backtest_jackpot(DATASET_V472[0]["pred"], DATASET_V472[0]["actual"], "video")
    assert r["hits"] == 13 and r["n"] == 17, f"Back-test wrong: {r}"
    assert triple_lock_vote("2", "2", "X") == ("2", "MEDIUM")
    assert triple_lock_vote("1", "X", "2") == ("X", "LOW")
    assert triple_lock_vote("1", "1", "1", veto=True) == ("1", "MEDIUM")

    t1 = Tier1Engine()
    nse_d = t1.decide_nse(price=99, target=134, stop=90, raw_prob=0.69, cost_kes=1000)
    assert nse_d.action == "TRADE" and nse_d.stake_kes > 0
    jp_d = t1.decide_jackpot([{
        "home": "Arsenal", "away": "Real Madrid", "hx": 1.6, "ax": 1.4,
        "elo_h": 1750, "elo_a": 1780, "out_h": ["FWD"], "out_a": [],
        "pos_diff": 2, "avg_goals": 2.1, "ref_cards": 4.8,
    }])
    assert jp_d["code"] == "X"
    assert t1.freeze_check("MIN_PROB")["allowed"] is False

    tmp_cb = CircuitBreaker(max_loss_pct=0.15, state_path="cb_verify.json")
    tmp_br = BankrollManager(bankroll_kes=10000, state_path="br_verify.json")
    tmp_bd = BubbleDetector(tmp_cb, tmp_br)
    dotcom = tmp_bd.check_all({
        "nasi_pe": 200.0, "margin_debt_change_pct": 80.0,
        "ipo_day1_jump_pct": 250.0, "cbk_rate_change_6m": 1.75,
        "t_bill_91d": 14.0, "bond_10y": 12.0,
    })
    assert dotcom["level"] == "RED" and tmp_cb.max_loss_pct == 0.10 and tmp_br.max_per_ticket_pct == 0.005
    normal_b = tmp_bd.check_all({
        "nasi_pe": 11.2, "margin_debt_change_pct": 8.0,
        "ipo_day1_jump_pct": 15.0, "cbk_rate_change_6m": -0.5,
        "t_bill_91d": 8.75, "bond_10y": 13.2,
    })
    assert normal_b["level"] == "GREEN" and tmp_cb.max_loss_pct == 0.15
    assert tmp_br.can_bet(200)[0] is True and tmp_br.can_bet(500)[0] is False
    cb_trip = tmp_cb.check("SCOM", 18.65, 15.80)
    assert cb_trip["action"] == "SELL_NOW_AND_TRIP"

    qr = QuantReasoner(bubble_detector=tmp_bd)
    mr = qr.reason_mega_pick("Fulham - Brentford", {"understat": "X", "odds": "2", "form": "2", "news": "2"})
    assert mr["pick"] == "2" and mr["strong"] is True
    sr = qr.reason_stock("SCOM", 18.65, 17.00, 24.00)
    assert sr["decision"] == "BUY / HOLD", sr
    # Deep in the drawdown (-14%, <1% above the breaker trip price) the engine must stay defensive.
    sr_near_trip = qr.reason_stock("SCOM", 18.65, 16.00, 24.00)
    assert sr_near_trip["decision"] == "HOLD", sr_near_trip

    fv_calc = FairValueCalculator()
    scom_fv = fv_calc.combined_fair_value(
        dcf_fv=fv_calc.dcf(70, 6, 15, shares_outstanding_billions=40.1, net_debt_billions=50)["fair_value"],
        pe_fv=fv_calc.pe_multiple(1.55, 12.0)["fair_value"],
        div_fv=fv_calc.dividend_discount(1.20, 15, 4)["fair_value"],
        current_price=18.65,
        ticker="SCOM",
    )
    # Hand-checked: DCF 15.60 (50%) + P/E 18.60 (30%) + Dividend 10.91 (20%) = 15.56
    assert abs(scom_fv["fair_value"] - 15.56) < 0.05, scom_fv
    assert scom_fv["signal"].startswith("SELL"), scom_fv  # 18.65 is above the 17.12 sell zone
    scom_cheap = fv_calc.combined_fair_value(
        dcf_fv=15.60, pe_fv=18.60, div_fv=10.91, current_price=12.00, ticker="SCOM",
    )
    assert "BUY" in scom_cheap["signal"], scom_cheap  # 12.00 is inside the 13.23 buy zone

    for fn in ("cb_verify.json", "br_verify.json"):
        rp = app_path(fn)
        if os.path.exists(rp):
            try:
                os.remove(rp)
            except Exception:
                pass

    resolved_tmp = app_path(tmp_cal_path)
    if os.path.exists(resolved_tmp):
        try:
            os.remove(resolved_tmp)
        except Exception:
            pass
    eng = UnifiedCalibrationEngine(path=tmp_cal_path)
    r1 = eng.calibrate_games([("1", "2", 0.72, "Rule7_away_upset")], source="video")
    assert not r1.get("skipped")
    assert eng.rule_weights["Rule7_away_upset"] < 1.0
    r2 = eng.calibrate_games([("1", "2", 0.72, "Rule7_away_upset")], source="video")
    assert r2.get("skipped") is True
    r3 = eng.calibrate_games([("2", "2", 0.60, "Rule5_away_attack")], source="video")
    assert not r3.get("skipped")
    assert eng.rule_weights["Rule5_away_attack"] > 1.0
    if os.path.exists(resolved_tmp):
        try:
            os.remove(resolved_tmp)
        except Exception:
            pass
    return True


# ================= PART 3: MULTIMODAL LEARNING ENGINE v2.1 + v1.0 COMPAT =================
class Reader:
    PHOTO = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".gif", ".heic"}
    VIDEO = {".mp4", ".mov", ".mkv", ".avi", ".webm", ".m4v"}
    FILE = {".pdf", ".docx", ".doc", ".xlsx", ".xls", ".csv", ".txt", ".json", ".md", ".html"}

    def read(self, path):
        if not path or not os.path.exists(path):
            return {"type": "unknown", "path": path, "text": "", "error": f"File not found: {path}"}
        ext = os.path.splitext(path)[1].lower()
        if ext in self.PHOTO:
            return self.photo(path)
        if ext in self.VIDEO:
            return self.video(path)
        if ext in self.FILE:
            return self.file(path)
        return {"type": "unknown", "path": path, "text": "", "error": f"Unsupported extension {ext}"}

    def photo(self, path):
        out = {"type": "photo", "path": path, "text": "", "meta": {}}
        if not os.path.exists(path):
            out["error"] = f"File not found: {path}"
            return out
        if Image is None:
            out["error"] = "Pillow not installed: pip install Pillow"
            return out
        ext = os.path.splitext(path)[1].lower()
        if ext == ".heic":
            try:
                import pillow_heif
                pillow_heif.register_heif_opener()
            except ImportError:
                out["ocr_note"] = "Install pillow-heif to open .heic photos"
        try:
            with Image.open(path) as img:
                out["meta"] = {"size": img.size, "mode": img.mode, "format": img.format}
                if pytesseract:
                    out["text"] = pytesseract.image_to_string(img)
                else:
                    out["ocr_note"] = "Install tesseract + pytesseract for server OCR (client OCR active)"
        except Exception as e:
            out["error"] = f"{type(e).__name__}: {e}"
        return out

    def video(self, path, fps_sample=1, max_frames=30, frame_dir=None):
        out = {"type": "video", "path": path, "text": "", "frames": [], "meta": {}}
        if not os.path.exists(path):
            out["error"] = f"File not found: {path}"
            return out
        if cv2 is None:
            out["error"] = "opencv-python not installed: pip install opencv-python"
            return out
        cap = None
        try:
            cap = cv2.VideoCapture(path)
            if not cap.isOpened():
                out["error"] = f"Unable to open video: {path}"
                return out
            raw_fps = cap.get(cv2.CAP_PROP_FPS)
            fps = float(raw_fps) if raw_fps and raw_fps > 0 and raw_fps == raw_fps else 30.0
            total = int(cap.get(cv2.CAP_PROP_FRAME_COUNT) or 0)
            out["meta"] = {
                "fps": round(fps, 1),
                "frames_total": total,
                "duration_sec": round(total / fps, 1) if fps > 0 else 0.0,
            }
            step = max(1, int(round(fps * max(0.1, float(fps_sample)))))
            save_dir = frame_dir or tempfile.mkdtemp(prefix="mm_frames_")
            os.makedirs(save_dir, exist_ok=True)
            out["meta"]["frame_dir"] = save_dir
            texts = []
            idx = 0
            while len(out["frames"]) < max_frames:
                ret, frame = cap.read()
                if not ret:
                    break
                if idx % step == 0:
                    fp = os.path.join(save_dir, f"frame_{len(out['frames']):03d}.jpg")
                    cv2.imwrite(fp, frame)
                    t_sec = round(idx / fps, 1)
                    out["frames"].append({"frame": idx, "time_sec": t_sec, "path": fp})
                    if pytesseract:
                        gray = cv2.cvtColor(frame, cv2.COLOR_BGR2GRAY)
                        t = pytesseract.image_to_string(gray)
                        if t.strip():
                            texts.append(f"[{t_sec:.0f}s] {t.strip()}")
                idx += 1
            out["text"] = "\n".join(texts)
        except Exception as e:
            out["error"] = f"{type(e).__name__}: {e}"
        finally:
            if cap is not None:
                cap.release()
        return out

    def file(self, path):
        if not os.path.exists(path):
            return {"type": "file", "path": path, "text": "", "error": f"File not found: {path}"}
        ext = os.path.splitext(path)[1].lower()
        if ext == ".pdf":
            return self._pdf(path)
        if ext == ".docx":
            return self._docx(path)
        if ext == ".doc":
            return {"type": "doc", "path": path, "text": "", "error": "Legacy .doc binary format unsupported; convert to .docx"}
        if ext in (".xlsx", ".xls"):
            return self._xlsx(path)
        if ext == ".csv":
            return self._csv(path)
        if ext in (".txt", ".md", ".html"):
            return self._txt(path)
        if ext == ".json":
            return self._json(path)
        return {"type": "file", "path": path, "text": "", "error": f"No handler for {ext}"}

    def _pdf(self, path):
        out = {"type": "pdf", "path": path, "text": "", "pages": 0, "tables": []}
        if fitz is None:
            out["error"] = "PyMuPDF not installed: pip install PyMuPDF"
            return out
        try:
            with fitz.open(path) as doc:
                out["pages"] = len(doc)
                txt = []
                for i, page in enumerate(doc):
                    txt.append(f"\n--- PAGE {i+1} ---\n{page.get_text()}")
                    try:
                        for tab in page.find_tables():
                            out["tables"].append(tab.extract())
                    except Exception:
                        pass
                out["text"] = "\n".join(txt)
        except Exception as e:
            out["error"] = f"{type(e).__name__}: {e}"
        return out

    def _docx(self, path):
        out = {"type": "docx", "path": path, "text": "", "tables": []}
        if docx is None:
            out["error"] = "python-docx not installed: pip install python-docx"
            return out
        try:
            d = docx.Document(path)
            out["text"] = "\n".join([p.text for p in d.paragraphs])
            out["tables"] = [[[c.text for c in r.cells] for r in t.rows] for t in d.tables]
        except Exception as e:
            out["error"] = f"{type(e).__name__}: {e}"
        return out

    def _xlsx(self, path):
        out = {"type": "xlsx", "path": path, "text": "", "tables": []}
        if pd is not None:
            try:
                with pd.ExcelFile(path) as xl:
                    for s in xl.sheet_names:
                        df = xl.parse(s)
                        out["tables"].append({"sheet": s, "rows": len(df), "cols": list(df.columns), "data": df.head(20).to_dict("records")})
                        out["text"] += f"\n--- {s} ---\n{df.to_string()[:4000]}"
                return out
            except Exception as e:
                out["error"] = f"{type(e).__name__}: {e}"
                return out
        if openpyxl is not None:
            wb = None
            try:
                wb = openpyxl.load_workbook(path, data_only=True)
                for ws in wb.worksheets:
                    rows = [[c for c in row] for row in ws.iter_rows(values_only=True)][:50]
                    out["tables"].append({"sheet": ws.title, "rows": len(rows), "data": rows[:20]})
                    out["text"] += f"\n--- {ws.title} ---\n" + "\n".join(str(r) for r in rows[:20])
                return out
            except Exception as e:
                out["error"] = f"{type(e).__name__}: {e}"
                return out
            finally:
                if wb is not None:
                    wb.close()
        out["error"] = "Install pandas + openpyxl: pip install pandas openpyxl"
        return out

    def _csv(self, path):
        out = {"type": "csv", "path": path, "text": "", "rows": []}
        try:
            with open(path, "r", encoding="utf-8", errors="ignore", newline="") as f:
                r = list(csv.DictReader(f))
                out["rows"] = r[:200]
                out["text"] = "\n".join([str(x) for x in r[:50]])
        except Exception as e:
            out["error"] = f"{type(e).__name__}: {e}"
        return out

    def _txt(self, path):
        try:
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                return {"type": "txt", "path": path, "text": f.read()}
        except Exception as e:
            return {"type": "txt", "path": path, "text": "", "error": f"{type(e).__name__}: {e}"}

    def _json(self, path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            return {"type": "json", "path": path, "data": data, "text": json.dumps(data, indent=2)[:8000]}
        except Exception as e:
            return {"type": "json", "path": path, "text": "", "error": f"{type(e).__name__}: {e}"}


class Analyser:
    TICKERS = ["SCOM", "EQTY", "KCB", "COOP", "EABL", "DTB", "KPLC", "SASN", "BAT", "NCBA", "NVDA", "AAPL", "TSLA", "MSFT", "ABSA", "SBIC", "IMH", "JUB", "BRIT", "CIC"]
    SIGNALS = {
        "bullish": ["buy", "upgrade", "profit up", "surge", "rally", "dividend", "record", "breakout", "growth", "beat", "strong", "positive", "expansion", "approval"],
        "bearish": ["sell", "downgrade", "loss", "drop", "crash", "cut", "miss", "weak", "warning", "suspend", "halt", "risk", "negative", "deficit", "debt", "fraud", "fine"],
        "jackpot": ["jackpot", "mega", "pro13", "sportpesa", "midweek", "1x2", "odds", "draw", "btts", "xg", "away", "home", "ft", "ht", "match"],
    }

    def analyse(self, read_out):
        text = (read_out.get("text") or "").strip()
        if not text:
            return {"summary": "No text extracted", "numbers": {}, "tickers": [], "sentiment": "neutral", "entities": {}, "raw_len": 0, "jackpot": {}}
        low = text.lower()
        nums = {
            "prices_kes": re.findall(r"KES\s*[\d,]+(?:\.\d+)?", text, re.I)[:20],
            "percents": re.findall(r"[+-]?\d+(?:\.\d+)?\s*%", text)[:30],
            "billions": re.findall(r"\d+(?:\.\d+)?\s*(?:bn|billion|trn|trillion)", text, re.I)[:15],
            "odds": re.findall(r"\b[1-9]\.\d{2}\b", text)[:30],
            "dates": re.findall(r"\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b|\b20\d{2}-\d{2}-\d{2}\b", text)[:15],
            "scores": re.findall(r"\b\d+\s*[-:]\s*\d+\b", text)[:20],
        }
        tickers = sorted({t for t in self.TICKERS if re.search(rf"\b{t}(?:\.NR)?\b", text, re.I)})
        bull = sum(len(re.findall(rf"\b{re.escape(w)}\b", low)) for w in self.SIGNALS["bullish"])
        bear = sum(len(re.findall(rf"\b{re.escape(w)}\b", low)) for w in self.SIGNALS["bearish"])
        sent = "bullish" if bull > bear + 1 else ("bearish" if bear > bull + 1 else "neutral")
        is_jp = sum(len(re.findall(rf"\b{re.escape(w)}\b", low)) for w in self.SIGNALS["jackpot"]) >= 2
        jp_codes = re.findall(r"\b([1X2](?:\s*,\s*[1X2]){4,16})\b", text, re.I)
        jp_codes = [re.sub(r"\s+", "", c.upper()) for c in jp_codes]
        jp_info = {}
        if is_jp or jp_codes:
            jp_info = {
                "is_jackpot": True,
                "codes_found": jp_codes[:5],
                "1_count": len(re.findall(r"(?<![A-Z0-9])1(?![A-Z0-9.])", text)),
                "X_count": len(re.findall(r"(?<![A-Z0-9])X(?![A-Z0-9])", text)),
                "2_count": len(re.findall(r"(?<![A-Z0-9])2(?![A-Z0-9.])", text)),
                "has_postponed": "postponed" in low or "pp" in low.split(),
                "has_won": "won" in low or "winner" in low or "congratulations" in low,
                "has_lost": "lost" in low or "better luck" in low or "0/" in text or "5/16" in text,
            }
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        summary = " | ".join(lines[:4])[:400]
        return {
            "summary": summary, "raw_len": len(text), "lines": len(lines),
            "tickers": tickers, "sentiment": sent, "bull_hits": bull, "bear_hits": bear,
            "numbers": nums, "jackpot": jp_info,
        }


class Learner:
    def __init__(self, memory_path="mm_memory.json"):
        self.memory_path = memory_path
        self.mem = load_json(memory_path, {"lessons": [], "facts": {}, "patterns": {}, "jackpot_history": [], "accuracy": {}, "ticker_hits": {}})
        self.mem.setdefault("lessons", [])
        self.mem.setdefault("facts", {})
        self.mem.setdefault("patterns", {})
        self.mem.setdefault("jackpot_history", [])
        self.mem.setdefault("accuracy", {})
        self.mem.setdefault("ticker_hits", {})

    def save(self):
        return save_json_atomic(self.memory_path, self.mem)

    def _fingerprint(self, source, summary, full_text="", analysis=None):
        jp_codes = (analysis or {}).get("jackpot", {}).get("codes_found", [])
        basis = f"{source}|{summary[:160]}|{len(full_text)}|{'/'.join(jp_codes)}"
        return hashlib.sha256(basis.encode("utf-8", errors="ignore")).hexdigest()[:16]

    def learn(self, source, read_out, analysis, outcome=None):
        if analysis.get("summary") == "No text extracted" and not outcome and not read_out.get("text"):
            return {"status": "SKIPPED", "reason": "No text extracted", "total_lessons": len(self.mem["lessons"])}

        fp = self._fingerprint(source, analysis.get("summary", ""), read_out.get("text", ""), analysis)
        if outcome is None and any(l.get("fingerprint") == fp for l in self.mem["lessons"]):
            return {"status": "DUPLICATE", "fingerprint": fp, "total_lessons": len(self.mem["lessons"])}

        lesson = {
            "ts": datetime.now().isoformat()[:19],
            "fingerprint": fp,
            "source": source,
            "type": read_out.get("type"),
            "summary": analysis.get("summary", "")[:300],
            "tickers": analysis.get("tickers", []),
            "sentiment": analysis.get("sentiment"),
            "jackpot": analysis.get("jackpot", {}),
            "outcome": outcome,
        }
        self.mem["lessons"].append(lesson)
        self.mem["lessons"] = self.mem["lessons"][-500:]
        for t in analysis.get("tickers", []):
            self.mem["ticker_hits"][t] = self.mem["ticker_hits"].get(t, 0) + 1
            self.mem["facts"].setdefault(t, []).append({"ts": lesson["ts"], "sentiment": analysis["sentiment"], "summary": lesson["summary"][:120]})
            self.mem["facts"][t] = self.mem["facts"][t][-20:]
        if analysis.get("jackpot", {}).get("is_jackpot"):
            self.mem["jackpot_history"].append(lesson)
            self.mem["jackpot_history"] = self.mem["jackpot_history"][-100:]
            jp = analysis["jackpot"]
            if jp.get("codes_found") and jp.get("has_lost"):
                p = jp["codes_found"][0]
                if p.count("X") == 0:
                    self.mem["patterns"]["zero_draw_losses"] = self.mem["patterns"].get("zero_draw_losses", 0) + 1
            if jp.get("has_postponed"):
                self.mem["patterns"]["postponed_seen"] = self.mem["patterns"].get("postponed_seen", 0) + 1
        if outcome:
            k = str(outcome.get("rule", "general"))
            a = self.mem["accuracy"].setdefault(k, {"hits": 0, "total": 0})
            a["total"] += 1
            if parse_win(outcome.get("hit", False)):
                a["hits"] += 1
            a["rate"] = round(a["hits"] / a["total"], 3)
        self.save()
        return {"lesson_id": len(self.mem["lessons"]), "fingerprint": fp, "total_lessons": len(self.mem["lessons"]), "patterns": self.mem["patterns"]}

    def recall(self, query):
        q = str(query or "").lower()
        hits = [l for l in self.mem["lessons"] if q in json.dumps(l).lower()]
        return hits[-10:]

    def report(self):
        return {
            "total_lessons": len(self.mem["lessons"]),
            "top_tickers": sorted(self.mem["ticker_hits"].items(), key=lambda x: -x[1])[:10],
            "jackpots_seen": len(self.mem["jackpot_history"]),
            "patterns": self.mem["patterns"],
            "accuracy": self.mem["accuracy"],
            "advice": self._advice(),
        }

    def _advice(self):
        adv = []
        if self.mem["patterns"].get("zero_draw_losses", 0) >= 1:
            adv.append("RULE: Never play 0 Draws on Mega 17 - enforce min 5 X.")
        if self.mem["patterns"].get("postponed_seen", 0) >= 1:
            adv.append("RULE: Check postponed games on matchday - 16/17 still loses jackpot.")
        for rule, a in self.mem["accuracy"].items():
            if a["total"] >= 5 and a["rate"] < 0.50:
                adv.append(f"WARN: Rule '{rule}' hit rate {a['rate']*100:.0f}% < 50% - lower weight.")
        return adv or ["Keep feeding photos/videos/files to build edge."]


class MultimodalLearningEngine:
    def __init__(self, memory_path="mm_memory.json"):
        self.reader = Reader()
        self.analyser = Analyser()
        self.learner = Learner(memory_path)

    def ingest_path(self, path, outcome=None):
        r = self.reader.read(path)
        a = self.analyser.analyse(r)
        l = self.learner.learn(os.path.basename(path), r, a, outcome=outcome)
        return {"read": {k: v for k, v in r.items() if k != "text"}, "text_preview": (r.get("text") or "")[:600], "analysis": a, "learned": l}

    def ingest_text(self, text, source="manual", outcome=None):
        r = {"type": "text", "text": text}
        a = self.analyser.analyse(r)
        l = self.learner.learn(source, r, a, outcome=outcome)
        return {"analysis": a, "learned": l}

    def ingest_base64(self, b64, filename, outcome=None):
        b64 = str(b64 or "")
        if "," in b64 and b64.strip().startswith("data:"):
            b64 = b64.split(",", 1)[1]
        try:
            data = base64.b64decode(b64, validate=False)
        except Exception as exc:
            return {"read": {"type": "unknown", "error": f"Invalid base64 payload: {exc}"}, "text_preview": "", "analysis": {}}
        ext = os.path.splitext(os.path.basename(str(filename or "")))[1][:10] or ".bin"
        with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as f:
            f.write(data)
            tmp = f.name
        try:
            return self.ingest_path(tmp, outcome=outcome)
        finally:
            try:
                os.remove(tmp)
            except Exception:
                pass

    def memory_report(self):
        return self.learner.report()

    def recall(self, q):
        return self.learner.recall(q)


class MultimodalEngine:
    """v1.0 API compatibility shim backed by Reader + Analyser + Learner."""

    def __init__(self, mem_path="mm_memory.json"):
        self.mem_path = mem_path
        self.core = MultimodalLearningEngine(memory_path=mem_path)

    def read_file(self, path):
        res = self.core.reader.read(path)
        return res.get("text") or res.get("error", "")

    def read_image(self, path):
        res = self.core.reader.photo(path)
        return res.get("text") or res.get("error") or res.get("ocr_note", "")

    def read_video_frames(self, path, every_sec=2, max_frames=20):
        res = self.core.reader.video(path, fps_sample=1.0 / max(0.2, float(every_sec)), max_frames=max_frames)
        if res.get("error"):
            return res["error"]
        return res.get("text") or f"Extracted {len(res.get('frames', []))} frames"

    def analyze(self, text, source="upload"):
        out = self.core.ingest_text(text, source=source)
        a = out["analysis"]
        return {
            "source": source,
            "date": datetime.now().isoformat()[:16],
            "chars": a.get("raw_len", 0),
            "tickers": a.get("tickers", []),
            "numbers": a.get("numbers", {}),
            "sentiment": a.get("sentiment", "neutral"),
            "is_jackpot": bool(a.get("jackpot", {}).get("is_jackpot", False)),
            "summary": a.get("summary", ""),
        }

    def save_memory(self):
        return self.core.learner.save()

    def report(self):
        return self.core.memory_report()


# ================= SHARED RUNTIME & WEB APP SERVER (PORT 8765) =================
_RUNTIME = None
_RUNTIME_LOCK = threading.Lock()


def get_runtime(allow_network=True):
    """Initialize all engines once in a thread-safe singleton."""
    global _RUNTIME
    with _RUNTIME_LOCK:
        if _RUNTIME is None:
            cal = UnifiedCalibrationEngine()
            xg_prov = AutoXGProvider(allow_network=allow_network)
            form_prov = AutoFormProvider(allow_network=allow_network)
            nse_prices = NSEPriceProvider(allow_network=allow_network)
            cb = CircuitBreaker(max_loss_pct=0.15)
            br = BankrollManager(bankroll_kes=10000.0)
            bd = BubbleDetector(cb, br)
            bubble_updater = BubbleAutoUpdater(bd, allow_network=allow_network)
            fv_calc = FairValueCalculator()
            reasoner = QuantReasoner(bubble_detector=bd)
            fv_tab = FairValueTab(fv_calc, reasoner, breaker=cb)
            picker = AutoPicker(
                Elo(),
                XGModelDixonColes(),
                form=None,
                xg_provider=xg_prov,
                calibration_engine=cal,
                reasoner=reasoner,
            )
            _RUNTIME = {
                "cal": cal,
                "mm": MultimodalLearningEngine(),
                "nse": UnifiedQuantModel(),
                "nse_prices": nse_prices,
                "tier1": Tier1Engine(),
                "xg_prov": xg_prov,
                "form_prov": form_prov,
                "picker": picker,
                "cb": cb,
                "bankroll": br,
                "bubble": bd,
                "bubble_updater": bubble_updater,
                "fv_calc": fv_calc,
                "reasoner": reasoner,
                "fv_tab": fv_tab,
                "allow_network": bool(allow_network),
            }
        return _RUNTIME


def _build_default_mega17():
    return [
        {"id": i + 1, "home": h, "away": a, "league": "ENG2" if i in (0, 1, 2, 3, 8, 9, 12) else "EPL", "odds": {"1": o1, "X": ox, "2": o2}}
        for i, (h, a, o1, ox, o2, _pk) in enumerate(FIXTURES_PRO13)
    ]


INDEX_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Quant Master v5.8 — Live Internet + AI Reasoning</title>
<style>
  :root {
    --bg: #0b1120; --card: #151e32; --card2: #0f172a; --line: #27344f;
    --text: #e2e8f0; --muted: #94a3b8; --green: #22c55e; --amber: #f59e0b; --red: #ef4444; --blue: #38bdf8;
  }
  * { box-sizing: border-box; }
  body { font-family: system-ui, -apple-system, sans-serif; background: var(--bg); color: var(--text); margin: 0; padding: 12px; }
  .wrap { max-width: 1100px; margin: 0 auto; }
  header { display: flex; justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap; margin-bottom: 12px; }
  h1 { font-size: 20px; margin: 0; }
  .sub { font-size: 12px; color: var(--muted); }
  .badge { font-size: 11px; padding: 4px 10px; border-radius: 999px; background: #052e16; color: #86efac; border: 1px solid #166534; font-weight: 700; }
  .tabs { display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 12px; }
  .tab { background: var(--card); color: var(--muted); border: 1px solid var(--line); padding: 9px 14px; border-radius: 10px; cursor: pointer; font-weight: 700; font-size: 13px; }
  .tab.active { background: var(--green); color: #052e16; border-color: var(--green); }
  .panel { display: none; }
  .panel.active { display: block; }
  .card { background: var(--card); border: 1px solid var(--line); border-radius: 14px; padding: 14px; margin-bottom: 12px; }
  .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 10px; }
  label { display: block; font-size: 11px; color: var(--muted); margin-bottom: 4px; font-weight: 600; }
  input, select, textarea { width: 100%; background: var(--card2); color: #fff; border: 1px solid var(--line); border-radius: 8px; padding: 9px; font-size: 13px; }
  button.btn { background: var(--green); color: #052e16; border: 0; border-radius: 10px; padding: 10px 14px; font-weight: 800; cursor: pointer; font-size: 13px; }
  button.btn.sec { background: #334155; color: #fff; }
  button.btn.warn { background: var(--amber); color: #111827; }
  button.btn.danger { background: var(--red); color: #fff; }
  .kpi { background: var(--card2); border: 1px solid var(--line); border-radius: 10px; padding: 10px; }
  .kpi .k { font-size: 11px; color: var(--muted); }
  .kpi .v { font-size: 18px; font-weight: 800; margin-top: 2px; }
  .codebox { background: #022c22; border: 1px solid #166534; color: #86efac; padding: 12px; border-radius: 10px; font-family: ui-monospace, monospace; font-size: 14px; font-weight: 700; word-break: break-all; }
  .status-green { color: #4ade80; } .status-yellow { color: #fbbf24; } .status-red { color: #f87171; }
  table { width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 8px; }
  th, td { text-align: left; padding: 7px 6px; border-bottom: 1px solid var(--line); }
  th { color: var(--muted); }
  pre { background: var(--card2); border: 1px solid var(--line); border-radius: 10px; padding: 10px; font-size: 12px; overflow-x: auto; white-space: pre-wrap; margin: 8px 0 0; }
  .row-actions { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 10px; }
  .toast { position: fixed; left: 12px; right: 12px; bottom: 14px; background: #7f1d1d; color: #fff; padding: 10px 14px; border-radius: 10px; font-size: 13px; display: none; z-index: 50; }
</style>
</head>
<body>
<div class="wrap">
  <header>
    <div>
      <h1>Quant Master &amp; Sports Jackpot v5.8</h1>
      <div class="sub">CircuitBreaker • 2% Bankroll • Bubble Detector • Fair Value • AI Reasoner • Understat + Live NSE Prices</div>
    </div>
    <div style="display:flex;gap:8px;align-items:center">
      <button class="btn sec" style="padding:5px 10px;font-size:11px" onclick="toggleInternet()" id="netBtn">Internet: ON</button>
      <div class="badge" id="bubbleBadge">Bubble: Loading...</div>
    </div>
  </header>

  <div class="tabs">
    <div class="tab active" data-tab="protect">1. Protection &amp; Bubble</div>
    <div class="tab" data-tab="fairvalue">2. Fair Value + Reasoner</div>
    <div class="tab" data-tab="jackpot">3. Mega 17 + Understat</div>
    <div class="tab" data-tab="nse">4. NSE Trade &amp; Breaker</div>
    <div class="tab" data-tab="learn">5. Multimodal &amp; Calib</div>
  </div>

  <!-- TAB 1: PROTECTION & BUBBLE -->
  <div id="protect" class="panel active">
    <div class="card">
      <h3>Bubble Warning Dashboard (5 Macro Signals)</h3>
      <div class="grid">
        <div><label>NASI P/E (&gt;15 danger)</label><input id="b_pe" type="number" step="0.1" value="11.2"></div>
        <div><label>Margin Debt YoY % (&gt;20)</label><input id="b_margin" type="number" step="0.5" value="8.0"></div>
        <div><label>IPO Day-1 Jump % (&gt;80)</label><input id="b_ipo" type="number" step="1" value="15"></div>
        <div><label>CBK 6m Change pp (&gt;=1.5)</label><input id="b_cbk" type="number" step="0.1" value="-0.5"></div>
        <div><label>91-Day T-Bill %</label><input id="b_t91" type="number" step="0.05" value="8.75"></div>
        <div><label>10Y Bond Yield %</label><input id="b_b10" type="number" step="0.1" value="13.2"></div>
      </div>
      <div class="row-actions">
        <button class="btn" onclick="checkBubble(false)">Check Bubble Signals</button>
        <button class="btn sec" onclick="checkBubble(true)">Refresh Live CBK + Save</button>
      </div>
      <div id="bubbleOut" style="margin-top:10px"></div>
    </div>

    <div class="card">
      <h3>2% Bankroll Manager (Jackpot Risk Cap)</h3>
      <div class="grid">
        <div><label>Bet Stake (KES)</label><input id="br_stake" type="number" value="200"></div>
        <div><label>Win Payout (KES)</label><input id="br_payout" type="number" value="1000"></div>
        <div><label>New Bankroll (Reset)</label><input id="br_new" type="number" value="10000"></div>
      </div>
      <div class="row-actions">
        <button class="btn" onclick="checkCanBet()">Check Can Bet</button>
        <button class="btn sec" onclick="recordBet(true)">Record WIN</button>
        <button class="btn warn" onclick="recordBet(false)">Record LOSS</button>
        <button class="btn danger" onclick="resetWeekend()">Reset Weekend</button>
      </div>
      <pre id="brOut">Loading bankroll status...</pre>
    </div>
  </div>

  <!-- TAB 2: FAIR VALUE + REASONER -->
  <div id="fairvalue" class="panel">
    <div class="card">
      <h3>Fair Value Calculator (DCF 50% + P/E 30% + Dividend 20%)</h3>
      <div class="grid">
        <div><label>Ticker</label><input id="fv_ticker" value="SCOM"></div>
        <div><label>Current Price (KES)</label><input id="fv_price" type="number" step="0.01" value="18.65"></div>
        <div><label>EPS</label><input id="fv_eps" type="number" step="0.01" value="1.55"></div>
        <div><label>Fair P/E</label><input id="fv_pe" type="number" step="0.1" value="12.0"></div>
        <div><label>Next Dividend</label><input id="fv_div" type="number" step="0.01" value="1.20"></div>
        <div><label>Req Return r (%)</label><input id="fv_r" type="number" step="0.1" value="15"></div>
        <div><label>Div Growth g (%)</label><input id="fv_g" type="number" step="0.1" value="4"></div>
        <div><label>FCF (Billions)</label><input id="fv_fcf" type="number" step="0.1" value="70"></div>
        <div><label>Shares (Billions)</label><input id="fv_sh" type="number" step="0.1" value="40.1"></div>
        <div><label>Net Debt (Billions)</label><input id="fv_nd" type="number" step="0.1" value="50"></div>
      </div>
      <div class="row-actions">
        <button class="btn" onclick="calcFairValue()">Calculate Fair Value &amp; Reasoner</button>
        <button class="btn sec" onclick="fetchLivePrice('fv_ticker','fv_price')">Fetch Live Price</button>
      </div>
      <div id="fvOut" style="margin-top:10px"></div>
    </div>
  </div>

  <!-- TAB 3: MEGA 17 + UNDERSTAT -->
  <div id="jackpot" class="panel">
    <div class="card">
      <h3>Locked Mega Jackpot 17 Code</h3>
      <div class="codebox" id="lockedCode">Loading...</div>
      <div class="row-actions">
        <button class="btn" onclick="runPro13()">Run AutoPicker (PRO13 + Understat)</button>
        <button class="btn sec" onclick="copyText('lockedCode')">Copy Locked Code</button>
      </div>
      <div id="jpOut" style="margin-top:10px"></div>
    </div>

    <div class="card">
      <h3>AI Reasoner — Single Match (Understat + Odds + Form + News)</h3>
      <div class="grid">
        <div><label>Match</label><input id="rm_name" value="Fulham - Brentford"></div>
        <div><label>Understat Vote</label><select id="rm_u"><option>X</option><option>1</option><option>2</option></select></div>
        <div><label>Odds Vote</label><select id="rm_o"><option>2</option><option>1</option><option>X</option></select></div>
        <div><label>Form Vote</label><select id="rm_f"><option>2</option><option>1</option><option>X</option></select></div>
        <div><label>News Vote</label><select id="rm_n"><option>2</option><option>1</option><option>X</option></select></div>
      </div>
      <div class="row-actions">
        <button class="btn" onclick="reasonMatch()">Run 5-Path Test-Time Compute</button>
      </div>
      <pre id="rmOut"></pre>
    </div>
  </div>

  <!-- TAB 4: NSE TRADE & BREAKER -->
  <div id="nse" class="panel">
    <div class="card">
      <h3>Circuit Breaker Check (Auto-Tightened by Bubble)</h3>
      <div class="grid">
        <div><label>Ticker</label><input id="cb_ticker" value="SCOM.NR"></div>
        <div><label>Entry Price</label><input id="cb_entry" type="number" step="0.01" value="18.65"></div>
        <div><label>Current Price</label><input id="cb_curr" type="number" step="0.01" value="16.50"></div>
      </div>
      <div class="row-actions">
        <button class="btn" onclick="checkBreaker()">Check Breaker</button>
        <button class="btn sec" onclick="fetchLivePrice('cb_ticker','cb_curr')">Fetch Live Price</button>
        <button class="btn danger" onclick="resetBreaker()">Reset Breaker</button>
      </div>
      <pre id="cbOut"></pre>
    </div>

    <div class="card">
      <h3>NSE Equity Trade Decision</h3>
      <div class="grid">
        <div><label>Ticker</label><input id="nse_ticker" value="EQTY.NR"></div>
        <div><label>Entry Price</label><input id="nse_entry" type="number" step="0.01" value="99"></div>
        <div><label>Stop Price</label><input id="nse_stop" type="number" step="0.01" value="90"></div>
        <div><label>Target Price</label><input id="nse_target" type="number" step="0.01" value="134"></div>
        <div><label>Raw Prob</label><input id="nse_prob" type="number" step="0.01" value="0.69"></div>
        <div><label>Capital (KES)</label><input id="nse_cap" type="number" value="1500000"></div>
      </div>
      <div class="row-actions">
        <button class="btn" onclick="evalNSE()">Evaluate NSE Trade</button>
        <button class="btn sec" onclick="fetchLivePrice('nse_ticker','nse_entry')">Fetch Live Price</button>
      </div>
      <pre id="nseOut"></pre>
    </div>
  </div>

  <!-- TAB 5: MULTIMODAL & CALIB -->
  <div id="learn" class="panel">
    <div class="card">
      <h3>Multimodal Text / News / Slip Learner</h3>
      <textarea id="mm_text" rows="4" placeholder="Paste news snippet, earnings report, or jackpot slip text..."></textarea>
      <div class="row-actions">
        <button class="btn" onclick="ingestText()">Analyse &amp; Learn</button>
        <button class="btn sec" onclick="loadCalib()">Refresh Calibration Summary</button>
      </div>
      <pre id="mmOut"></pre>
    </div>
  </div>
</div>
<div id="toast" class="toast"></div>

<script>
document.querySelectorAll('.tab').forEach(t => {
  t.onclick = () => {
    document.querySelectorAll('.tab').forEach(x => x.classList.remove('active'));
    document.querySelectorAll('.panel').forEach(x => x.classList.remove('active'));
    t.classList.add('active');
    document.getElementById(t.dataset.tab).classList.add('active');
  };
});

async function api(path, body) {
  const opts = body ? {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(body)} : {};
  let res;
  try { res = await fetch(path, opts); }
  catch (e) { return {error: 'Cannot reach the local server: ' + e}; }
  try { return await res.json(); }
  catch (e) { return {error: 'Unexpected server response (HTTP ' + res.status + ')'}; }
}

function esc(v) {
  return String(v).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

let toastTimer = null;
function toast(msg) {
  const el = document.getElementById('toast');
  el.innerText = msg;
  el.style.display = 'block';
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.style.display = 'none'; }, 4500);
}

function copyText(id) {
  const txt = document.getElementById(id).innerText;
  if (navigator.clipboard) navigator.clipboard.writeText(txt);
}

let netEnabled = true;
async function toggleInternet() {
  const r = await api('/api/network/toggle', {enable: !netEnabled});
  netEnabled = !!r.allow_network;
  document.getElementById('netBtn').innerText = 'Internet: ' + (netEnabled ? 'ON' : 'OFF');
}

async function fetchLivePrice(tickerId, priceId) {
  const ticker = document.getElementById(tickerId).value.trim();
  const r = await api('/api/nse/price?ticker=' + encodeURIComponent(ticker));
  if (r && r.price) {
    document.getElementById(priceId).value = r.price;
    if (r.stale || r.source === 'sun_baseline_fallback') toast('Offline baseline price shown, not a live quote.');
  } else {
    toast((r && r.error) || 'No price available.');
  }
}

async function loadState() {
  const s = await api('/api/state');
  if (s.error) { toast(s.error); return; }
  netEnabled = !!s.allow_network;
  document.getElementById('netBtn').innerText = 'Internet: ' + (netEnabled ? 'ON' : 'OFF');
  document.getElementById('lockedCode').innerText = s.locked_mega_17;
  document.getElementById('brOut').innerText = JSON.stringify(s.bankroll, null, 2);
  if (s.bubble) renderBubble(s.bubble);
}

function renderBubble(b) {
  const cls = b.level === 'RED' ? 'status-red' : (b.level === 'YELLOW' ? 'status-yellow' : 'status-green');
  document.getElementById('bubbleBadge').innerHTML = `Bubble: <span class="${cls}">${b.level} (${b.score})</span>`;
  let html = `<div class="kpi"><div class="k">Status &amp; Active Caps</div><div class="v ${cls}">${b.level} (${b.score}) — Breaker ${b.breaker_pct}% | Ticket ${b.ticket_stake_pct}% | Weekend ${b.weekend_limit_pct}%</div></div>`;
  html += `<table><tr><th>Signal</th><th>Value</th><th>Limit</th><th>Status</th></tr>`;
  (b.signals || []).forEach(sig => {
    html += `<tr><td>${sig.name}</td><td>${sig.value}</td><td>&gt; ${sig.threshold}</td><td class="${sig.triggered?'status-red':'status-green'}">${sig.triggered?'TRIGGERED':'OK'}</td></tr>`;
  });
  html += `</table><pre>${(b.actions || []).join('\\n')}</pre>`;
  document.getElementById('bubbleOut').innerHTML = html;
}

async function checkBubble(live) {
  const payload = live ? {use_live: true} : {
    nasi_pe: +document.getElementById('b_pe').value,
    margin_debt_change_pct: +document.getElementById('b_margin').value,
    ipo_day1_jump_pct: +document.getElementById('b_ipo').value,
    cbk_rate_change_6m: +document.getElementById('b_cbk').value,
    t_bill_91d: +document.getElementById('b_t91').value,
    bond_10y: +document.getElementById('b_b10').value,
  };
  const r = await api('/api/bubble', payload);
  if (r.error) { toast(r.error); return; }
  renderBubble(r);
  loadState();
}

async function checkCanBet() {
  const r = await api('/api/bankroll/can_bet', {stake: +document.getElementById('br_stake').value});
  document.getElementById('brOut').innerText = JSON.stringify(r, null, 2);
}

async function recordBet(won) {
  const r = await api('/api/bankroll/record', {
    stake: +document.getElementById('br_stake').value,
    won: won,
    payout: won ? +document.getElementById('br_payout').value : 0,
  });
  document.getElementById('brOut').innerText = JSON.stringify(r, null, 2);
}

async function resetWeekend() {
  const r = await api('/api/bankroll/reset', {new_bankroll: +document.getElementById('br_new').value});
  document.getElementById('brOut').innerText = JSON.stringify(r, null, 2);
}

async function calcFairValue() {
  const r = await api('/api/fairvalue', {
    ticker: document.getElementById('fv_ticker').value,
    current_price: +document.getElementById('fv_price').value,
    eps: document.getElementById('fv_eps').value,
    fair_pe: +document.getElementById('fv_pe').value,
    dividend_next: document.getElementById('fv_div').value,
    r_pct: +document.getElementById('fv_r').value,
    g_pct: +document.getElementById('fv_g').value,
    fcf_billions: document.getElementById('fv_fcf').value,
    shares_billions: +document.getElementById('fv_sh').value,
    net_debt_billions: +document.getElementById('fv_nd').value,
  });
  if (r.error) { document.getElementById('fvOut').innerHTML = `<pre>${esc(r.error)}${r.notes ? '\\n' + esc(r.notes.join(' | ')) : ''}</pre>`; return; }
  document.getElementById('fvOut').innerHTML = `
    <div class="grid">
      <div class="kpi"><div class="k">Fair Value</div><div class="v">${r.fair_value}</div></div>
      <div class="kpi"><div class="k">Buy Zone (-15%)</div><div class="v status-green">&lt;= ${r.buy_zone}</div></div>
      <div class="kpi"><div class="k">Sell Zone (+10%)</div><div class="v status-red">&gt;= ${r.sell_zone}</div></div>
      <div class="kpi"><div class="k">Upside</div><div class="v">${r.upside_pct}%</div></div>
    </div>
    <pre>${r.notes && r.notes.length ? esc(r.notes.join(' | ')) + '\\n' : ''}Signal: ${esc(r.signal)}\\nReasoner: ${r.reasoner_decision}\\nAuto Breaker Trip (if bought at Buy Zone): ${r.auto_breaker_trip_if_buy_at_buy_zone}\\n\\n${r.reasoning}</pre>
  `;
}

async function runPro13() {
  const r = await api('/api/jackpot/pro13', {});
  if (r.error) { document.getElementById('jpOut').innerText = r.error; return; }
  let html = `<div class="codebox">${r.code_str}</div>`;
  html += `<table><tr><th>#</th><th>Match</th><th>Pick</th><th>4-Source Votes</th><th>Confidence</th></tr>`;
  r.rows.forEach(x => {
    html += `<tr><td>${x.id}</td><td>${x.match}</td><td><b>${x.pick}</b></td><td>${JSON.stringify(x.votes_4)}</td><td>${(x.confidence*100).toFixed(0)}%</td></tr>`;
  });
  html += `</table>`;
  document.getElementById('jpOut').innerHTML = html;
}

async function reasonMatch() {
  const r = await api('/api/reason/match', {
    game_name: document.getElementById('rm_name').value,
    votes: {
      understat: document.getElementById('rm_u').value,
      odds: document.getElementById('rm_o').value,
      form: document.getElementById('rm_f').value,
      news: document.getElementById('rm_n').value,
    },
    n_paths: 5,
  });
  document.getElementById('rmOut').innerText = r.reasoning || r.error || '';
}

async function checkBreaker() {
  const r = await api('/api/breaker/check', {
    ticker: document.getElementById('cb_ticker').value,
    entry_price: +document.getElementById('cb_entry').value,
    current_price: +document.getElementById('cb_curr').value,
  });
  document.getElementById('cbOut').innerText = JSON.stringify(r, null, 2);
}

async function resetBreaker() {
  const r = await api('/api/breaker/reset', {ticker: document.getElementById('cb_ticker').value});
  document.getElementById('cbOut').innerText = JSON.stringify(r, null, 2);
}

async function evalNSE() {
  const r = await api('/api/nse/eval', {
    ticker: document.getElementById('nse_ticker').value,
    entry: +document.getElementById('nse_entry').value,
    stop: +document.getElementById('nse_stop').value,
    target: +document.getElementById('nse_target').value,
    raw_prob: +document.getElementById('nse_prob').value,
    total_kes: +document.getElementById('nse_cap').value,
  });
  document.getElementById('nseOut').innerText = JSON.stringify(r, null, 2);
}

async function ingestText() {
  const r = await api('/api/mm/ingest_text', {text: document.getElementById('mm_text').value, source: 'mobile_ui'});
  document.getElementById('mmOut').innerText = JSON.stringify(r, null, 2);
}

async function loadCalib() {
  const r = await api('/api/calib/summary');
  document.getElementById('mmOut').innerText = JSON.stringify(r, null, 2);
}

loadState();
</script>
</body>
</html>
"""


MAX_BODY_BYTES = 2 * 1024 * 1024
try:
    DEFAULT_PORT = int(os.environ.get("QM_PORT") or 8765)
except ValueError:
    DEFAULT_PORT = 8765


class QuantAppHandler(http.server.BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        return

    def _send_bytes(self, body, content_type, code=200):
        try:
            self.send_response(code)
            self.send_header("Content-Type", content_type)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError):
            pass  # the WebView navigated away; nothing to do

    def _send_json(self, obj, code=200):
        body = json.dumps(json_safe(obj), indent=2, allow_nan=False).encode("utf-8")
        self._send_bytes(body, "application/json; charset=utf-8", code)

    def _send_html(self, html_str, code=200):
        self._send_bytes(html_str.encode("utf-8"), "text/html; charset=utf-8", code)

    def _read_json(self):
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            raise ValueError("Invalid Content-Length header")
        if length <= 0:
            return {}
        if length > MAX_BODY_BYTES:
            raise ValueError("Request body too large")
        raw = self.rfile.read(length).decode("utf-8", errors="replace")
        if not raw.strip():
            return {}
        data = json.loads(raw)
        if not isinstance(data, dict):
            raise ValueError("JSON body must be an object")
        return data

    def do_GET(self):
        try:
            rt = get_runtime()
            parsed = urllib.parse.urlparse(self.path)
            path = parsed.path
            qs = urllib.parse.parse_qs(parsed.query)

            if path in ("/", "/index.html"):
                return self._send_html(INDEX_HTML)
            if path == "/favicon.ico":
                self.send_response(204)
                self.send_header("Content-Length", "0")
                self.end_headers()
                return
            if path == "/api/health":
                return self._send_json({"ok": True, "version": __VERSION__, "data_dir": DATA_DIR, "allow_network": rt["allow_network"]})
            if path == "/api/diagnostics":
                with _IO_LOCK:
                    errs = list(IO_ERRORS[-50:])
                return self._send_json({"version": __VERSION__, "android": _is_android_runtime(), "data_dir": DATA_DIR, "recent_io_errors": errs})
            if path == "/api/state":
                return self._send_json({
                    "version": __VERSION__,
                    "data_dir": DATA_DIR,
                    "allow_network": rt["allow_network"],
                    "locked_mega_17": LOCKED_MEGA_17_TEXT,
                    "breaker_pct": round(rt["cb"].max_loss_pct * 100.0, 1),
                    "tripped": rt["cb"].tripped,
                    "bankroll": rt["bankroll"].status(),
                    "bubble": rt["bubble_updater"].last_result,
                    "saved_fair_values": rt["fv_tab"].saved,
                })
            if path == "/api/nse/price":
                ticker = (qs.get("ticker") or ["SCOM.NR"])[0]
                force = (qs.get("refresh") or ["0"])[0] == "1"
                return self._send_json(rt["nse_prices"].get_price(ticker, force_refresh=force))
            if path == "/api/calib/summary":
                return self._send_json(rt["cal"].summary_dict())
            return self._send_json({"error": "Not found"}, code=404)
        except Exception as exc:
            _record_io_error("do_GET", exc)
            return self._send_json({"error": f"{type(exc).__name__}: {exc}"}, code=500)

    def do_POST(self):
        try:
            rt = get_runtime()
            body = self._read_json()
        except Exception as exc:
            return self._send_json({"error": f"Invalid request: {exc}"}, code=400)

        path = urllib.parse.urlparse(self.path).path
        try:
            if path == "/api/network/toggle":
                enable = bool(body.get("enable", not rt["allow_network"]))
                rt["allow_network"] = enable
                rt["xg_prov"].allow_network = enable
                rt["form_prov"].allow_network = enable
                rt["bubble_updater"].allow_network = enable
                rt["nse_prices"].allow_network = enable
                return self._send_json({"ok": True, "allow_network": enable})

            if path == "/api/bubble":
                if body.get("use_live"):
                    res = rt["bubble_updater"].run_once()
                else:
                    res = rt["bubble_updater"].run_once(override_data=body)
                return self._send_json(res)

            if path == "/api/bankroll/can_bet":
                ok, msg = rt["bankroll"].can_bet(num(body.get("stake"), 0))
                return self._send_json({"allowed": ok, "reason": msg, "status": rt["bankroll"].status()})

            if path == "/api/bankroll/record":
                msg = rt["bankroll"].record_result(num(body.get("stake"), 0), body.get("won", False), num(body.get("payout"), 0))
                return self._send_json({"message": msg, "status": rt["bankroll"].status()})

            if path == "/api/bankroll/reset":
                st = rt["bankroll"].reset_weekend(body.get("new_bankroll"))
                return self._send_json({"status": st})

            if path == "/api/breaker/check":
                res = rt["cb"].check(body.get("ticker", ""), num(body.get("entry_price"), 0), num(body.get("current_price"), 0))
                return self._send_json(res)

            if path == "/api/breaker/reset":
                msg = rt["cb"].reset(body.get("ticker", ""))
                return self._send_json({"message": msg, "tripped": rt["cb"].tripped})

            if path == "/api/fairvalue":
                res = rt["fv_tab"].calculate(
                    ticker=body.get("ticker", ""),
                    current_price=body.get("current_price", 0),
                    eps=body.get("eps"),
                    fair_pe=body.get("fair_pe", 5.5),
                    dividend_next=body.get("dividend_next"),
                    r_pct=body.get("r_pct", 15),
                    g_pct=body.get("g_pct", 4),
                    fcf_billions=body.get("fcf_billions"),
                    fcf_growth=body.get("fcf_growth", 6),
                    discount=body.get("discount", 15),
                    shares_billions=body.get("shares_billions", 1.0),
                    net_debt_billions=body.get("net_debt_billions", 0.0),
                )
                return self._send_json(res)

            if path == "/api/reason/match":
                res = rt["reasoner"].reason_mega_pick(
                    game_name=body.get("game_name", "Match"),
                    votes=body.get("votes", {}),
                    bubble_data=body.get("bubble_data"),
                    n_paths=body.get("n_paths", 5),
                )
                return self._send_json(res)

            if path == "/api/jackpot/pro13":
                fixtures = _build_default_mega17()
                slip = rt["picker"].pick_all(fixtures, auto_enrich=rt["allow_network"])
                rows = []
                for g in fixtures:
                    gid = g["id"]
                    d = slip["details"][gid]
                    rows.append({
                        "id": gid,
                        "match": f"{g['home']} vs {g['away']}",
                        "pick": d["pick"],
                        "confidence": d["confidence"],
                        "votes_4": d.get("votes_4", {}),
                    })
                return self._send_json({"code_str": slip["code_str"], "rows": rows, "doubles": slip["doubles"]})

            if path == "/api/nse/eval":
                res = rt["nse"].evaluate_equity_ui(
                    ticker=body.get("ticker", "EQTY.NR"),
                    entry=body.get("entry", 99),
                    stop=body.get("stop", 90),
                    target=body.get("target", 134),
                    raw_prob=body.get("raw_prob", 0.69),
                    total_kes=body.get("total_kes", 1500000.0),
                )
                return self._send_json(res)

            if path == "/api/mm/ingest_text":
                res = rt["mm"].ingest_text(str(body.get("text", "") or ""), source=str(body.get("source", "ui")))
                return self._send_json(res)

            return self._send_json({"error": "Unknown endpoint"}, code=404)
        except (ValueError, TypeError, KeyError) as exc:
            # Bad user input (e.g. text in a number field) is a client error, not a server crash.
            return self._send_json({"error": f"Invalid input: {type(exc).__name__}: {exc}"}, code=400)
        except Exception as exc:
            _record_io_error(f"do_POST({path})", exc)
            return self._send_json({"error": f"{type(exc).__name__}: {exc}"}, code=500)


class ReusableTCPServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
    allow_reuse_address = True
    daemon_threads = True


def _bind_server(host, preferred_port, strict=False, span=20):
    """Create the HTTP server, hopping to the next free port unless `strict` is set (no probe/bind race)."""
    last_exc = None
    ports = [preferred_port] if strict else list(range(preferred_port, preferred_port + span))
    for p in ports:
        try:
            return ReusableTCPServer((host, p), QuantAppHandler), p
        except OSError as exc:
            last_exc = exc
    raise OSError(f"Could not bind {host}:{preferred_port} ({last_exc})")


def _pick_free_port(host, preferred_port):
    """Kept for backwards compatibility: returns the first bindable port at or above preferred_port."""
    for p in range(preferred_port, preferred_port + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as probe:
            if os.name != "nt":
                probe.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            try:
                probe.bind((host, p))
                return p
            except OSError:
                continue
    return preferred_port


def _kivy_available():
    try:
        import importlib.util as _iu
        return _iu.find_spec("kivy") is not None
    except Exception:
        return False


def _wait_for_server(url, seconds=8.0):
    deadline = time.time() + seconds
    while time.time() < deadline:
        try:
            with urllib.request.urlopen(url + "api/health", timeout=1.0) as r:
                if r.status == 200:
                    return True
        except Exception:
            time.sleep(0.15)
    return False


def _launch_android_kivy_webview(url):
    """Show the local UI in a full-screen Android WebView on top of a Kivy window (SDL2 bootstrap).

    Returns True when the Kivy app ran and was closed by the user, False when Kivy/pyjnius is unavailable
    (e.g. the p4a `webview` bootstrap, where the Java activity already hosts the WebView)."""
    try:
        from kivy.app import App
        from kivy.clock import Clock
        from kivy.uix.label import Label
    except Exception:
        return False

    class QuantAPKApp(App):
        def build(self):
            self._status = Label(text="Starting Quant Master...\nIf this stays, open Chrome:\n" + url)
            Clock.schedule_once(self._attach_webview, 0.5)
            return self._status

        def on_pause(self):
            return True  # keep the process (and the HTTP server thread) alive when the app is backgrounded

        def _attach_webview(self, _dt):
            try:
                from android.runnable import run_on_ui_thread
                from jnius import autoclass
                WebView = autoclass("android.webkit.WebView")
                WebViewClient = autoclass("android.webkit.WebViewClient")
                LayoutParams = autoclass("android.view.ViewGroup$LayoutParams")
                PythonActivity = autoclass("org.kivy.android.PythonActivity")
                activity = PythonActivity.mActivity

                @run_on_ui_thread
                def _create():
                    wv = WebView(activity)
                    st = wv.getSettings()
                    st.setJavaScriptEnabled(True)
                    st.setDomStorageEnabled(True)
                    st.setLoadWithOverviewMode(True)
                    st.setUseWideViewPort(True)
                    st.setAllowFileAccess(False)
                    st.setAllowContentAccess(False)
                    wv.setBackgroundColor(0xFF0B1120)
                    wv.setWebViewClient(WebViewClient())
                    wv.loadUrl(url)
                    activity.addContentView(wv, LayoutParams(LayoutParams.MATCH_PARENT, LayoutParams.MATCH_PARENT))
                    wv.requestFocus()

                _create()
            except Exception as exc:
                self._status.text = f"WebView failed:\n{exc}\n\nOpen in Chrome:\n{url}"

    try:
        QuantAPKApp().run()
        return True
    except Exception as exc:
        _record_io_error("kivy_webview", exc)
        return False


def serve_app(host="127.0.0.1", port=DEFAULT_PORT, open_browser=False, allow_network=True, start_bubble_scheduler=True):
    rt = get_runtime(allow_network=allow_network)
    on_android = _is_android_runtime()
    use_kivy = on_android and _kivy_available()
    # The p4a `webview` bootstrap always loads one fixed port, so only hop ports when our own Kivy
    # WebView will be told the final URL.
    server, actual_port = _bind_server(host, int(port), strict=(on_android and not use_kivy))
    if start_bubble_scheduler:
        rt["bubble_updater"].start_daily_auto(hour=18, minute=0)
    url = f"http://{host}:{actual_port}/"
    print(f"Quant Master v{__VERSION__} running at {url} (data_dir={DATA_DIR}, network={'ON' if allow_network else 'OFF'})", flush=True)

    if on_android:
        worker = threading.Thread(target=server.serve_forever, name="qm-http", daemon=True)
        worker.start()
        _wait_for_server(url)
        try:
            if use_kivy and _launch_android_kivy_webview(url):
                return
            # webview bootstrap (or Kivy failed): the Java activity shows the page; keep Python alive for it.
            while worker.is_alive():
                time.sleep(1.0)
        finally:
            rt["bubble_updater"].stop()
            try:
                server.shutdown()
                server.server_close()
            except Exception:
                pass
        return

    if open_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down...")
    finally:
        rt["bubble_updater"].stop()
        server.server_close()


def _run_selftest():
    attach_v51_to_auto_xg_provider()
    assert verify_v51() is True
    rt = get_runtime(allow_network=False)
    res_b = rt["bubble_updater"].run_once()
    assert res_b["level"] in ("GREEN", "YELLOW", "RED")
    res_p = rt["picker"].pick_all(_build_default_mega17(), auto_enrich=False)
    assert len(res_p["code"]) == 13
    res_q = rt["nse_prices"].get_price("SCOM.NR", force_refresh=False)
    assert "price" in res_q and res_q["price"] > 0
    print(f"SELF-TEST OK - Quant Master v{__VERSION__} | DATA_DIR={DATA_DIR} | Bubble={res_b['level']} ({res_b['score']}) | PRO13={res_p['code_str']}")


def main():
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is not None:
                stream.reconfigure(errors="replace")
        except Exception:
            pass

    parser = argparse.ArgumentParser(description=f"Quant Master & Sports Jackpot v{__VERSION__}")
    parser.add_argument("--host", default="127.0.0.1", help="Server bind host")
    parser.add_argument("--port", type=int, default=DEFAULT_PORT, help="Server bind port (env QM_PORT)")
    parser.add_argument("--no-browser", action="store_true", help="Do not auto-open browser")
    parser.add_argument("--offline", action="store_true", help="Disable live internet fetching")
    parser.add_argument("--selftest", action="store_true", help="Run full verification self-test and exit")
    args, _unknown = parser.parse_known_args()  # tolerate extra launcher arguments injected on Android

    if args.selftest:
        _run_selftest()
        return

    serve_app(
        host=args.host,
        port=args.port,
        open_browser=(not args.no_browser),
        allow_network=(not args.offline),
        start_bubble_scheduler=True,
    )


if __name__ == "__main__":
    main()
