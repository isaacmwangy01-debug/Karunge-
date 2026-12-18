#!/usr/bin/env python3
"""
main.py — Quant Master & Sports Jackpot v5.9 (Full Integrated, Live-Internet & APK-Ready Edition)
=================================================================================================
Upgrades in v5.9 (Fixes Blank Screen in Android APK):
  - Native Android WebView Launcher (Kivy + PyJNIus): starts the local HTTP server in a
    background thread, waits for /api/health readiness, then renders the full UI in a
    hardware-accelerated Android WebView (JS + DOM Storage enabled).
  - Automatic Fallback: uses Kivy Label status screen or Android Intent browser if WebView
    is unavailable; runs normal desktop server + browser on PC/Termux.
  - Hardened UI JS: global error handling, visible API error banners, offline-safe startup
    so the UI never renders blank even if a network request fails.
  - Thread-safe locks on persistent state managers & server singletons.
"""

import argparse
import base64
from concurrent.futures import ThreadPoolExecutor
import csv
from dataclasses import asdict, dataclass
from datetime import date, datetime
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

__VERSION__ = "5.9.0-apk"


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
    except Exception:
        insecure_ctx = ssl._create_unverified_context()
        return urllib.request.urlopen(req, timeout=timeout, context=insecure_ctx)


def _is_android_runtime():
    """Detect whether execution is occurring inside an Android/APK environment."""
    if os.environ.get("ANDROID_ARGUMENT") or os.environ.get("ANDROID_PRIVATE"):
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
    "calib": 0.06,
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


def shannon_entropy(probs):
    h = 0.0
    for p in probs:
        if p > 1e-9:
            h -= p * math.log(p)
    return h


def _parse_ts_local_naive(ts_str):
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


# ================= v5.3 - v5.9 PROTECTION, VALUATION, BUBBLE & REASONER =================
def understat_pick(home, away):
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
    def __init__(self, max_loss_pct=0.15, cooldown_seconds=3600, state_path="circuit_breaker.json"):
        self._lock = threading.Lock()
        self.max_loss_pct = float(max_loss_pct)
        self.cooldown_seconds = int(cooldown_seconds)
        self.state_path = state_path
        saved = load_json(state_path, {})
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
    def __init__(self, circuit_breaker, bankroll_mgr):
        self.cb = circuit_breaker
        self.bankroll = bankroll_mgr
        self.history = []

    def check_all(self, data: dict):
        data = data or {}
        signals = []

        nasi_pe = float(data.get("nasi_pe", 11.2))
        signals.append(BubbleSignal(
            name="1. Valuations Too High",
            triggered=nasi_pe > 15.0,
            value=round(nasi_pe, 2),
            threshold=15.0,
            detail=f"NASI P/E {nasi_pe:.1f}x vs danger 15x. Dot-com was 200x, 2020 CAPE was 31x.",
        ))

        margin_chg = float(data.get("margin_debt_change_pct", 8.0))
        signals.append(BubbleSignal(
            name="2. Too Much Debt / Leverage",
            triggered=margin_chg > 20.0,
            value=round(margin_chg, 2),
            threshold=20.0,
            detail=f"Margin debt +{margin_chg:.1f}% YoY. 2008 banks were 31:1 leveraged.",
        ))

        ipo_jump = float(data.get("ipo_day1_jump_pct", 15.0))
        signals.append(BubbleSignal(
            name="3. Everyone Speculating",
            triggered=ipo_jump > 80.0,
            value=round(ipo_jump, 2),
            threshold=80.0,
            detail=f"Avg IPO Day-1 jump {ipo_jump:.0f}%. Dot-com was 200-300%.",
        ))

        cbk_chg = float(data.get("cbk_rate_change_6m", -0.5))
        signals.append(BubbleSignal(
            name="4. Rates Rising / Liquidity Drying",
            triggered=cbk_chg >= 1.5,
            value=round(cbk_chg, 2),
            threshold=1.5,
            detail=f"CBK {cbk_chg:+.2f}pp in 6 months. Fed hiked 4.75%->6.5% in 2000, 1%->5.25% in 2008.",
        ))

        tbill_91 = float(data.get("t_bill_91d", SUN.get("tbill_91", 8.75)))
        bond_10y = float(data.get("bond_10y", 13.2))
        spread = round(tbill_91 - bond_10y, 2)
        signals.append(BubbleSignal(
            name="5. Yield Curve Inverted / 'This Time Is Different'",
            triggered=spread > 0.0,
            value=spread,
            threshold=0.0,
            detail=f"91-day {tbill_91:.2f}% vs 10Y {bond_10y:.2f}% = spread {spread:+.2f}pp. Inverted in 2006 & Aug 2019 before crashes.",
        ))

        triggered_count = sum(1 for s in signals if s.triggered)
        level = "RED" if triggered_count >= 3 else ("YELLOW" if triggered_count == 2 else "GREEN")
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


class BubbleAutoUpdater:
    def __init__(self, detector, fetch_func=None, status_path="bubble_status.json", allow_network=True):
        self.detector = detector
        self.fetch_func = fetch_func or self.fetch_nse_cbk_data
        self.status_path = status_path
        self.allow_network = bool(allow_network)
        self.last_result = load_json(status_path, None)
        self.running = False
        self._thread = None

    def fetch_nse_cbk_data(self):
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

        def loop():
            while self.running:
                now = datetime.now()
                if now.hour == hour and now.minute == minute:
                    try:
                        self.run_once()
                    except Exception as exc:
                        _record_io_error("BubbleAutoUpdater.loop", exc)
                    time.sleep(61)
                time.sleep(30)

        self._thread = threading.Thread(target=loop, daemon=True)
        self._thread.start()
        return f"Bubble auto-update started - will run daily at {hour:02d}:{minute:02d} EAT"

    def stop(self):
        self.running = False


class NSEPriceProvider:
    def __init__(self, cache_path="nse_prices_cache.json", ttl_seconds=60, timeout=7, allow_network=True):
        self.cache_path = cache_path
        self.ttl_seconds = int(ttl_seconds)
        self.timeout = float(timeout)
        self.allow_network = bool(allow_network)
        self.cache = load_json(cache_path, {})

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
        cached = self.cache.get(symbol)
        if not force_refresh and isinstance(cached, dict):
            if (now_ts - float(cached.get("cached_ts", 0))) <= self.ttl_seconds:
                return {**cached, "from_cache": True}

        if self.allow_network:
            try:
                quote = self._from_yahoo_chart(symbol)
                if quote:
                    record = {**quote, "cached_ts": now_ts}
                    self.cache[symbol] = record
                    save_json_atomic(self.cache_path, self.cache)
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
        fb_price = fallback_map.get(symbol, 18.65)
        return {
            "ticker": symbol,
            "price": fb_price,
            "change_pct": 0.0,
            "currency": "KES" if symbol.endswith(".NR") else "USD",
            "source": "sun_baseline_fallback",
            "fetched_at": datetime.now().isoformat(timespec="seconds"),
            "from_cache": False,
        }


class FairValueCalculator:
    def dcf(self, fcf_billions, fcf_growth_pct, discount_rate_pct, years=5, terminal_growth_pct=3.0, shares_outstanding_billions=1.0, net_debt_billions=0.0):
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
        eps_v, pe_v = float(eps), float(fair_pe)
        if eps_v <= 0 or pe_v <= 0:
            return {"method": "P/E", "fair_value": None, "note": "EPS and Fair P/E must be > 0"}
        return {"method": "P/E", "fair_value": round(eps_v * pe_v, 2), "eps": eps_v, "fair_pe": pe_v}

    def dividend_discount(self, dividend_next_year, required_return_pct, dividend_growth_pct):
        div_v = float(dividend_next_year)
        r = float(required_return_pct) / 100.0
        g = float(dividend_growth_pct) / 100.0
        if div_v <= 0 or r <= g:
            return {"method": "Dividend", "fair_value": None, "note": "Dividend must be > 0 and r must be > g"}
        return {"method": "Dividend", "fair_value": round(div_v / (r - g), 2), "dividend": div_v, "r": required_return_pct, "g": dividend_growth_pct}

    def combined_fair_value(self, dcf_fv=None, pe_fv=None, div_fv=None, current_price=None, ticker=""):
        parts, weights, labels = [], [], []
        if dcf_fv is not None and float(dcf_fv) > 0:
            parts.append(float(dcf_fv)); weights.append(0.50); labels.append("DCF")
        if pe_fv is not None and float(pe_fv) > 0:
            parts.append(float(pe_fv)); weights.append(0.30); labels.append("P/E")
        if div_fv is not None and float(div_fv) > 0:
            parts.append(float(div_fv)); weights.append(0.20); labels.append("Dividend")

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
                "game": game_name, "pick": "X", "confidence": "0%", "votes": clean_votes,
                "paths_voted": {"1": 0, "X": n_paths, "2": 0}, "bubble": bubble,
                "tool_status": tool_status, "reasoning": cot, "strong": False,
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
            "game": game_name, "pick": best_pick, "confidence": f"{confidence * 100:.0f}%",
            "votes": clean_votes, "paths_voted": counts, "bubble": bubble,
            "tool_status": tool_status, "reasoning": cot, "strong": confidence >= 0.8,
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
        cot += "Low agreement -> Survival X.\n" if conf < 0.6 else "High agreement -> Trust it.\n"
        cot += f"DECISION: {best}"
        return cot

    def reason_stock(self, ticker, entry, current, fair_value, bubble_data=None):
        t = str(ticker or "").strip().upper()
        ent, curr, fv = float(entry or 0.0), float(current or 0.0), float(fair_value or 0.0)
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
            "ticker": t, "decision": decision, "loss_pct": round(loss_pct, 2),
            "upside_pct": round(upside, 2), "trip_price": round(trip_price, 2),
            "bubble": bubble_str, "reasoning": cot,
        }


class FairValueTab:
    def __init__(self, calc, reasoner, breaker=None, save_path="fair_values.json"):
        self.calc = calc
        self.reasoner = reasoner
        self.breaker = breaker
        self.save_path = save_path
        self.saved = load_json(save_path, {})

    def calculate(self, ticker, current_price, eps=None, fair_pe=5.5, dividend_next=None, r_pct=15, g_pct=4, fcf_billions=None, fcf_growth=6, discount=15, shares_billions=1.0, net_debt_billions=0.0):
        t = str(ticker or "").strip().upper()
        cp = float(current_price or 0.0)
        dcf_fv = None
        if fcf_billions is not None and fcf_billions != "":
            dcf_fv = self.calc.dcf(float(fcf_billions), float(fcf_growth or 6.0), float(discount or 15.0), shares_outstanding_billions=float(shares_billions or 1.0), net_debt_billions=float(net_debt_billions or 0.0)).get("fair_value")
        pe_fv = None
        if eps is not None and eps != "":
            pe_fv = self.calc.pe_multiple(float(eps), float(fair_pe or 5.5)).get("fair_value")
        div_fv = None
        if dividend_next is not None and dividend_next != "":
            div_fv = self.calc.dividend_discount(float(dividend_next), float(r_pct or 15.0), float(g_pct or 4.0)).get("fair_value")

        result = self.calc.combined_fair_value(dcf_fv=dcf_fv, pe_fv=pe_fv, div_fv=div_fv, current_price=cp, ticker=t)
        if "error" in result:
            return result

        reason = self.reasoner.reason_stock(ticker=t, entry=cp, current=cp, fair_value=result["fair_value"])
        result["reasoner_decision"] = reason["decision"]
        result["reasoning"] = reason["reasoning"]
        breaker_pct = self.breaker.max_loss_pct if self.breaker else 0.15
        result["auto_breaker_trip_if_buy_at_buy_zone"] = round(result["buy_zone"] * (1.0 - breaker_pct), 2)
        result["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M")

        self.saved[t] = result
        save_json_atomic(self.save_path, self.saved)
        return result


# ================= SELF-LEARNING =================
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

    @staticmethod
    def _normalize(rec):
        prob = float(rec.get("prob", rec.get("predicted", 0.5)))
        win = parse_win(rec.get("win", rec.get("outcome", rec.get("hit", False))))
        err = float(rec.get("error", prob - (1.0 if win else 0.0)))
        ts = rec.get("timestamp") or datetime.now().isoformat()
        return {
            "timestamp": str(ts), "ticker": str(rec.get("ticker", "UNKNOWN")),
            "prob": round(prob, 4), "win": win, "net": float(rec.get("net", 0.0)),
            "error": round(err, 4), "reason": str(rec.get("reason", "executed")),
            "features": rec.get("features") if isinstance(rec.get("features"), dict) else {},
        }

    def get_ticker_penalty(self, ticker):
        return round(float(self.ticker_penalty.get(ticker, 0.0)), 4)


# ================= SPORTS: ELO, DIXON-COLES, AUTOPICKER =================
class Elo:
    def __init__(self, base=1500.0, k=20.0, home_adv=65.0):
        self.ratings = {}
        self.base = base
        self.k = k
        self.home_adv = home_adv

    def rating(self, team):
        return self.ratings.get(team, self.base)

    def expected(self, home, away, include_home_adv=True):
        rh = self.rating(home) + (self.home_adv if include_home_adv else 0.0)
        ra = self.rating(away)
        return 1.0 / (1.0 + 10 ** ((ra - rh) / 400.0))

    def edge(self, home, away, include_home_adv=False):
        return self.expected(home, away, include_home_adv=include_home_adv) - 0.5


def _norm_team(name):
    return re.sub(r"[^a-z0-9\s]", " ", str(name or "").lower()).strip()


def _fuzzy_lookup(norm_name, table):
    if not norm_name or not table:
        return None
    if norm_name in table:
        return table[norm_name]
    tokens = set(norm_name.split())
    for k in table:
        if len(tokens & set(k.split())) > 0:
            return table[k]
    return None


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


def v471_predict(home_wins_last3, home_goals_home, away_goals_away, is_derby, league_avg_goals, points_gap):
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
        tl_pick, tl_conf = triple_lock_vote(feats["fotmob_pick"], feats["sofascore_pick"], feats["flashscore_pick"], veto=bool(feats.get("flashscore_xi_veto", False)))
        info["triple_lock_pick"] = tl_pick
        info["triple_lock_conf"] = tl_conf
        if tl_conf == "HIGH" or info.get("score_margin", 1.0) < 0.03:
            if tl_pick != pick:
                info["second"] = pick
                pick = tl_pick
                info["pick"] = tl_pick
    return pick, info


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

    def probs(self, hx, ax, league="EPL", is_home=True, draw_floor=None):
        mult = LEAGUE_HOME_ADV.get(league, self.home_boost) if is_home else 1.0
        hx_adj, ax_adj = max(0.05, hx * mult), max(0.05, ax)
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
        px *= LEAGUE_DRAW_MULT.get(league, 1.06)
        total = ph + px + pa
        if total <= 0:
            return (0.33, 0.34, 0.33)
        ph, px, pa = ph / total, px / total, pa / total
        floor = float(draw_floor) if draw_floor is not None else LEAGUE_DRAW_FLOOR.get(league, 0.28)
        if px < floor and (ph + pa) > 0:
            scale = (1.0 - floor) / (ph + pa)
            ph *= scale; pa *= scale; px = floor
        return (ph, px, pa)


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
        return round(max(0.5, 2.2 * t1 / max(1.0, home_adv)), 3), round(max(0.4, 2.2 * t2), 3), 0.15

    def pull_hx_ax(self, game, feats=None, match_history=None, return_breakdown=False, force_refresh=False):
        feats = feats or {}
        odds = game.get("odds", {}) or {}
        league = game.get("league", "EPL")
        h_adv = LEAGUE_HOME_ADV.get(league, 1.12)
        res = self.implied_xg_from_odds(odds, home_adv=h_adv)
        if res:
            hx, ax, w = res
            bd = {"odds_implied": {"hx": hx, "ax": ax, "weight": w}}
            return (hx, ax, "odds_implied", False, bd) if return_breakdown else (hx, ax, "odds_implied", False)
        return (1.35, 1.15, "default_baseline", False, {}) if return_breakdown else (1.35, 1.15, "default_baseline", False)

    def enrich_games(self, games, feats_dict=None, match_history=None, force_refresh=False):
        feats_dict = dict(feats_dict or {})
        for idx, g in enumerate(games):
            gid = g.get("id", idx)
            f = dict(feats_dict.get(gid, {}))
            hx, ax, src, home_adj, breakdown = self.pull_hx_ax(g, f, return_breakdown=True)
            f["hx"], f["ax"], f["xg_source"], f["home_adjusted"], f["xg_breakdown"] = hx, ax, src, home_adj, breakdown
            feats_dict[gid] = f
        return feats_dict


class AutoFormProvider:
    def __init__(self, timeout=6, season=None, allow_network=True):
        self.timeout = timeout
        self.allow_network = bool(allow_network)
        self.cache = {}


def parse_injury_impact(out_spec):
    if not out_spec:
        return 0.0, 0.0
    if isinstance(out_spec, (int, float)):
        val = min(0.25, 0.03 * float(out_spec))
        return val, val * 0.65
    return 0.0, 0.0


class AutoPicker:
    def __init__(self, elo, xg, form=None, jackpot=None, xg_provider=None, calibration_engine=None, reasoner=None):
        self.elo = elo
        self.xg = xg
        self.form = form
        self.jackpot = jackpot
        self.xg_provider = xg_provider or AutoXGProvider(allow_network=False)
        self.calibration_engine = calibration_engine
        self.reasoner = reasoner

    def pick_one(self, game, feats=None, h_out=0, a_out=0, match_history=None):
        feats = dict(feats or {})
        league = game.get("league", "EPL")
        odds = game.get("odds", {}) or {}
        hx, ax, xg_src, home_adj, breakdown = self.xg_provider.pull_hx_ax(game, feats, return_breakdown=True)
        p1, px, p2 = self.xg.probs(hx, ax, league, is_home=(not home_adj))
        try:
            o1, ox, o2 = float(odds["1"]), float(odds["X"]), float(odds["2"])
            inv = [1.0 / o1, 1.0 / ox, 1.0 / o2]
            s = sum(inv)
            c1, cx, c2 = inv[0] / s, inv[1] / s, inv[2] / s
        except Exception:
            c1 = cx = c2 = 1.0 / 3.0
        scores = sorted([("1", p1 + (p1 - c1) * 0.5), ("X", px + (px - cx) * 0.5), ("2", p2 + (p2 - c2) * 0.5)], key=lambda x: x[1], reverse=True)
        pick, second = scores[0][0], scores[1][0]
        u_vote = understat_pick({"npxG_per_game": hx, "npxGA_per_game": ax}, {"npxG_per_game": ax, "npxGA_per_game": hx})
        o_vote = ["1", "X", "2"][[c1, cx, c2].index(max(c1, cx, c2))]
        votes_4 = {"understat": u_vote, "odds": o_vote, "form": pick, "news": pick}
        info = {
            "p1": round(p1, 4), "px": round(px, 4), "p2": round(p2, 4),
            "xg_source": xg_src, "votes_4": votes_4, "confidence": round(max(p1, px, p2), 4),
            "entropy": round(shannon_entropy([p1, px, p2]), 4),
            "score_margin": round(scores[0][1] - scores[1][1], 4),
            "gap": round(abs(p1 - p2), 4), "pick": pick, "second": second, "reason": xg_src,
        }
        pick, info = apply_triple_lock(pick, info, feats)
        info["pick"] = pick
        return pick, info

    def pick_all(self, mega_17, feats_dict=None, injuries_dict=None, match_history=None, min_x_quota=5, n_doubles=3, auto_enrich=True):
        feats_dict = self.xg_provider.enrich_games(mega_17, feats_dict=feats_dict) if auto_enrich else dict(feats_dict or {})
        rows, details = [], {}
        for idx, g in enumerate(mega_17):
            gid = g.get("id", idx)
            pick, info = self.pick_one(g, feats_dict.get(gid, {}))
            rows.append({"id": gid, "idx": idx, "game": g, "pick": pick, "info": info})
            details[gid] = info
        code = [r["pick"] for r in rows]
        chaos = sorted(rows, key=lambda r: -r["info"]["entropy"])[:n_doubles]
        doubles = [{"game_num": r["idx"] + 1, "match": f"{r['game'].get('home')} vs {r['game'].get('away')}", "pair": f"{r['pick']}/{r['info']['second']}"} for r in chaos]
        return {"code": code, "code_str": ",".join(code), "details": details, "doubles": doubles}


class Tier1Engine:
    def __init__(self, bankroll_kes=462500, rules_frozen=True):
        self.bankroll = float(bankroll_kes)
        self.rules_frozen = bool(rules_frozen)


class UnifiedQuantModel:
    def __init__(self, journal_path="journal_v41.json", experience_path="experience.json", active_trades=None):
        self.learner = SelfLearningEngine(experience_path=experience_path, min_prob=MIN_PROB)

    def evaluate_equity_ui(self, ticker, entry, stop, target=134.0, raw_prob=0.69, total_kes=1500000.0, unsettled_kes=50000.0, eurobond_yld=9.0):
        entry = max(0.01, float(entry))
        stop = max(0.01, float(stop))
        target = max(0.01, float(target))
        tp_pct = ((target - entry) / entry) * 100.0
        sl_pct = max(0.01, ((entry - stop) / entry) * 100.0)
        cal_prob = clamp_prob(float(raw_prob) - 0.06 - self.learner.get_ticker_penalty(ticker))
        fee_pct = 0.41
        gross_ev = cal_prob * tp_pct - (1.0 - cal_prob) * sl_pct
        net_ev = gross_ev - fee_pct
        ev_to_cost = net_ev / max(0.01, fee_pct)
        b = max(0.01, tp_pct / sl_pct)
        kelly = max(0.0, min(MAX_KELLY, (cal_prob * b - (1.0 - cal_prob)) / b))
        avail = max(0.0, float(total_kes) - float(unsettled_kes)) * 0.65
        stake = round(avail * kelly * 0.5, 2)
        return {
            "ticker": ticker, "entry": round(entry, 2), "stop": round(stop, 2), "target": round(target, 2),
            "cal_prob": round(cal_prob, 4), "net_ev_pct": round(net_ev, 2), "ev_to_cost": round(ev_to_cost, 1),
            "kelly_pct": round(kelly * 100.0, 2), "stake_kes": stake,
            "execute": cal_prob >= MIN_PROB and ev_to_cost >= MIN_EV_TO_COST_MULT and stake >= MIN_TRADE_KES,
        }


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


class UnifiedCalibrationEngine:
    def __init__(self, path="sports_calibration.json"):
        self.path = path
        raw = load_json(path, {})
        self.conf = raw.get("conf", {"HIGH": {"n": 0, "hits": 0, "calibrated": 0.75}, "MEDIUM": {"n": 0, "hits": 0, "calibrated": 0.60}, "LOW": {"n": 0, "hits": 0, "calibrated": 0.50}})
        self.rule_weights = raw.get("rule_weights", {})
        self.jackpot_count = int(raw.get("jackpot_count", 0))

    def summary_dict(self):
        return {"version": __VERSION__, "jackpot_count": self.jackpot_count, "conf": self.conf, "rule_weights": self.rule_weights}


class MultimodalLearningEngine:
    def __init__(self, memory_path="mm_memory.json"):
        self.memory_path = memory_path
        self.mem = load_json(memory_path, {"lessons": []})

    def ingest_text(self, text, source="manual"):
        tickers = re.findall(r"\b(SCOM|EQTY|KCB|COOP|EABL|DTB|KPLC|BAT|NCBA|NVDA)\b", text.upper())
        entry = {"ts": datetime.now().isoformat()[:19], "source": source, "tickers": sorted(set(tickers)), "preview": text[:200]}
        self.mem.setdefault("lessons", []).append(entry)
        save_json_atomic(self.memory_path, self.mem)
        return {"saved": True, "entry": entry, "total_lessons": len(self.mem["lessons"])}


# ================= SHARED RUNTIME & WEB APP SERVER =================
_RUNTIME = None
_RUNTIME_LOCK = threading.Lock()


def get_runtime(allow_network=True):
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
            picker = AutoPicker(Elo(), XGModelDixonColes(), form=None, xg_provider=xg_prov, calibration_engine=cal, reasoner=reasoner)
            _RUNTIME = {
                "cal": cal, "mm": MultimodalLearningEngine(), "nse": UnifiedQuantModel(),
                "nse_prices": nse_prices, "tier1": Tier1Engine(), "xg_prov": xg_prov,
                "form_prov": form_prov, "picker": picker, "cb": cb, "bankroll": br,
                "bubble": bd, "bubble_updater": bubble_updater, "fv_calc": fv_calc,
                "reasoner": reasoner, "fv_tab": fv_tab, "allow_network": bool(allow_network),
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
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=1,user-scalable=no">
<title>Quant Master v5.9 — APK Ready</title>
<style>
  :root {
    --bg: #0b1120; --card: #151e32; --card2: #0f172a; --line: #27344f;
    --text: #e2e8f0; --muted: #94a3b8; --green: #22c55e; --amber: #f59e0b; --red: #ef4444;
  }
  * { box-sizing: border-box; }
  body { font-family: system-ui, -apple-system, sans-serif; background: var(--bg); color: var(--text); margin: 0; padding: 12px; }
  .wrap { max-width: 1100px; margin: 0 auto; }
  header { display: flex; justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap; margin-bottom: 12px; }
  h1 { font-size: 20px; margin: 0; }
  .sub { font-size: 12px; color: var(--muted); }
  .badge { font-size: 11px; padding: 4px 10px; border-radius: 999px; background: #052e16; color: #86efac; border: 1px solid #166534; font-weight: 700; }
  #errBanner { display: none; background: #7f1d1d; color: #fecaca; padding: 10px 12px; border-radius: 10px; margin-bottom: 10px; font-size: 12px; }
  .tabs { display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 12px; }
  .tab { background: var(--card); color: var(--muted); border: 1px solid var(--line); padding: 9px 14px; border-radius: 10px; cursor: pointer; font-weight: 700; font-size: 13px; }
  .tab.active { background: var(--green); color: #052e16; border-color: var(--green); }
  .panel { display: none; }
  .panel.active { display: block; }
  .card { background: var(--card); border: 1px solid var(--line); border-radius: 14px; padding: 14px; margin-bottom: 12px; }
  .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(145px, 1fr)); gap: 10px; }
  label { display: block; font-size: 11px; color: var(--muted); margin-bottom: 4px; font-weight: 600; }
  input, select, textarea { width: 100%; background: var(--card2); color: #fff; border: 1px solid var(--line); border-radius: 8px; padding: 9px; font-size: 13px; }
  button.btn { background: var(--green); color: #052e16; border: 0; border-radius: 10px; padding: 10px 14px; font-weight: 800; cursor: pointer; font-size: 13px; }
  button.btn.sec { background: #334155; color: #fff; }
  button.btn.warn { background: var(--amber); color: #111827; }
  button.btn.danger { background: var(--red); color: #fff; }
  .kpi { background: var(--card2); border: 1px solid var(--line); border-radius: 10px; padding: 10px; }
  .kpi .k { font-size: 11px; color: var(--muted); }
  .kpi .v { font-size: 17px; font-weight: 800; margin-top: 2px; }
  .codebox { background: #022c22; border: 1px solid #166534; color: #86efac; padding: 12px; border-radius: 10px; font-family: ui-monospace, monospace; font-size: 14px; font-weight: 700; word-break: break-all; }
  .status-green { color: #4ade80; } .status-yellow { color: #fbbf24; } .status-red { color: #f87171; }
  table { width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 8px; }
  th, td { text-align: left; padding: 7px 6px; border-bottom: 1px solid var(--line); }
  th { color: var(--muted); }
  pre { background: var(--card2); border: 1px solid var(--line); border-radius: 10px; padding: 10px; font-size: 12px; overflow-x: auto; white-space: pre-wrap; margin: 8px 0 0; }
  .row-actions { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 10px; }
</style>
</head>
<body>
<div class="wrap">
  <div id="errBanner"></div>
  <header>
    <div>
      <h1>Quant Master &amp; Sports Jackpot v5.9</h1>
      <div class="sub">CircuitBreaker • 2% Bankroll • Bubble Detector • Fair Value • AI Reasoner • APK Ready</div>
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
      <h3>AI Reasoner — Single Match</h3>
      <div class="grid">
        <div><label>Match</label><input id="rm_name" value="Fulham - Brentford"></div>
        <div><label>Understat Vote</label><select id="rm_u"><option>X</option><option>1</option><option>2</option></select></div>
        <div><label>Odds Vote</label><select id="rm_o"><option>2</option><option>1</option><option>X</option></select></div>
        <div><label>Form Vote</label><select id="rm_f"><option>2</option><option>1</option><option>X</option></select></div>
        <div><label>News Vote</label><select id="rm_n"><option>2</option><option>1</option><option>X</option></select></div>
      </div>
      <div class="row-actions"><button class="btn" onclick="reasonMatch()">Run 5-Path Test-Time Compute</button></div>
      <pre id="rmOut"></pre>
    </div>
  </div>

  <div id="nse" class="panel">
    <div class="card">
      <h3>Circuit Breaker Check</h3>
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

<script>
function showErr(msg) {
  const b = document.getElementById('errBanner');
  b.style.display = 'block';
  b.innerText = 'Error: ' + msg;
}
window.onerror = function(msg) { showErr(msg); };

document.querySelectorAll('.tab').forEach(t => {
  t.onclick = () => {
    document.querySelectorAll('.tab').forEach(x => x.classList.remove('active'));
    document.querySelectorAll('.panel').forEach(x => x.classList.remove('active'));
    t.classList.add('active');
    document.getElementById(t.dataset.tab).classList.add('active');
  };
});

async function api(path, body) {
  try {
    const opts = body ? {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(body)} : {};
    const res = await fetch(path, opts);
    return await res.json();
  } catch (e) {
    showErr(e.message || 'Network request failed');
    return {error: String(e)};
  }
}

function copyText(id) {
  const txt = document.getElementById(id).innerText;
  if (navigator.clipboard) navigator.clipboard.writeText(txt);
}

let netEnabled = true;
async function toggleInternet() {
  const r = await api('/api/network/toggle', {enable: !netEnabled});
  if (!r.error) {
    netEnabled = !!r.allow_network;
    document.getElementById('netBtn').innerText = 'Internet: ' + (netEnabled ? 'ON' : 'OFF');
  }
}

async function fetchLivePrice(tickerId, priceId) {
  const ticker = document.getElementById(tickerId).value.trim();
  const r = await api('/api/nse/price?ticker=' + encodeURIComponent(ticker));
  if (r && r.price) document.getElementById(priceId).value = r.price;
}

async function loadState() {
  const s = await api('/api/state');
  if (s.error) return;
  netEnabled = !!s.allow_network;
  document.getElementById('netBtn').innerText = 'Internet: ' + (netEnabled ? 'ON' : 'OFF');
  document.getElementById('lockedCode').innerText = s.locked_mega_17 || 'N/A';
  document.getElementById('brOut').innerText = JSON.stringify(s.bankroll, null, 2);
  if (s.bubble) renderBubble(s.bubble);
  else document.getElementById('bubbleBadge').innerText = 'Bubble: GREEN (Ready)';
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
  if (!r.error) { renderBubble(r); loadState(); }
}

async function checkCanBet() {
  const r = await api('/api/bankroll/can_bet', {stake: +document.getElementById('br_stake').value});
  document.getElementById('brOut').innerText = JSON.stringify(r, null, 2);
}

async function recordBet(won) {
  const r = await api('/api/bankroll/record', {
    stake: +document.getElementById('br_stake').value, won: won,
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
  if (r.error) { document.getElementById('fvOut').innerHTML = `<pre>${r.error}</pre>`; return; }
  document.getElementById('fvOut').innerHTML = `
    <div class="grid">
      <div class="kpi"><div class="k">Fair Value</div><div class="v">${r.fair_value}</div></div>
      <div class="kpi"><div class="k">Buy Zone (-15%)</div><div class="v status-green">&lt;= ${r.buy_zone}</div></div>
      <div class="kpi"><div class="k">Sell Zone (+10%)</div><div class="v status-red">&gt;= ${r.sell_zone}</div></div>
      <div class="kpi"><div class="k">Upside</div><div class="v">${r.upside_pct}%</div></div>
    </div>
    <pre>Signal: ${r.signal}\\nReasoner: ${r.reasoner_decision}\\nAuto Breaker Trip: ${r.auto_breaker_trip_if_buy_at_buy_zone}\\n\\n${r.reasoning}</pre>
  `;
}

async function runPro13() {
  const r = await api('/api/jackpot/pro13', {});
  if (r.error) return;
  let html = `<div class="codebox">${r.code_str}</div><table><tr><th>#</th><th>Match</th><th>Pick</th><th>4-Source Votes</th><th>Confidence</th></tr>`;
  r.rows.forEach(x => {
    html += `<tr><td>${x.id}</td><td>${x.match}</td><td><b>${x.pick}</b></td><td>${JSON.stringify(x.votes_4)}</td><td>${(x.confidence*100).toFixed(0)}%</td></tr>`;
  });
  document.getElementById('jpOut').innerHTML = html + `</table>`;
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
  document.getElementById('rmOut').innerText = r.reasoning || JSON.stringify(r, null, 2);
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


class QuantAppHandler(http.server.BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        return

    def _send_json(self, obj, code=200):
        body = json.dumps(obj, indent=2).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, html_str, code=200):
        body = html_str.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_json(self):
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0:
            return {}
        raw = self.rfile.read(length).decode("utf-8", errors="ignore")
        return json.loads(raw) if raw.strip() else {}

    def do_GET(self):
        rt = get_runtime()
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path
        qs = urllib.parse.parse_qs(parsed.query)

        if path in ("/", "/index.html"):
            return self._send_html(INDEX_HTML)
        if path == "/api/health":
            return self._send_json({"ok": True, "version": __VERSION__, "data_dir": DATA_DIR, "allow_network": rt["allow_network"]})
        if path == "/api/state":
            return self._send_json({
                "version": __VERSION__, "data_dir": DATA_DIR, "allow_network": rt["allow_network"],
                "locked_mega_17": LOCKED_MEGA_17_TEXT, "breaker_pct": round(rt["cb"].max_loss_pct * 100.0, 1),
                "tripped": rt["cb"].tripped, "bankroll": rt["bankroll"].status(),
                "bubble": rt["bubble_updater"].last_result, "saved_fair_values": rt["fv_tab"].saved,
            })
        if path == "/api/nse/price":
            ticker = (qs.get("ticker") or ["SCOM.NR"])[0]
            force = (qs.get("refresh") or ["0"])[0] == "1"
            return self._send_json(rt["nse_prices"].get_price(ticker, force_refresh=force))
        if path == "/api/calib/summary":
            return self._send_json(rt["cal"].summary_dict())
        return self._send_json({"error": "Not found"}, code=404)

    def do_POST(self):
        rt = get_runtime()
        try:
            body = self._read_json()
        except Exception as exc:
            return self._send_json({"error": f"Invalid JSON: {exc}"}, code=400)

        try:
            if self.path == "/api/network/toggle":
                enable = bool(body.get("enable", not rt["allow_network"]))
                rt["allow_network"] = enable
                rt["xg_prov"].allow_network = enable
                rt["form_prov"].allow_network = enable
                rt["bubble_updater"].allow_network = enable
                rt["nse_prices"].allow_network = enable
                return self._send_json({"ok": True, "allow_network": enable})
            if self.path == "/api/bubble":
                res = rt["bubble_updater"].run_once() if body.get("use_live") else rt["bubble_updater"].run_once(override_data=body)
                return self._send_json(res)
            if self.path == "/api/bankroll/can_bet":
                ok, msg = rt["bankroll"].can_bet(body.get("stake", 0))
                return self._send_json({"allowed": ok, "reason": msg, "status": rt["bankroll"].status()})
            if self.path == "/api/bankroll/record":
                msg = rt["bankroll"].record_result(body.get("stake", 0), body.get("won", False), body.get("payout", 0))
                return self._send_json({"message": msg, "status": rt["bankroll"].status()})
            if self.path == "/api/bankroll/reset":
                return self._send_json({"status": rt["bankroll"].reset_weekend(body.get("new_bankroll"))})
            if self.path == "/api/breaker/check":
                return self._send_json(rt["cb"].check(body.get("ticker", ""), body.get("entry_price", 0), body.get("current_price", 0)))
            if self.path == "/api/breaker/reset":
                return self._send_json({"message": rt["cb"].reset(body.get("ticker", "")), "tripped": rt["cb"].tripped})
            if self.path == "/api/fairvalue":
                return self._send_json(rt["fv_tab"].calculate(
                    ticker=body.get("ticker", ""), current_price=body.get("current_price", 0),
                    eps=body.get("eps"), fair_pe=body.get("fair_pe", 5.5), dividend_next=body.get("dividend_next"),
                    r_pct=body.get("r_pct", 15), g_pct=body.get("g_pct", 4), fcf_billions=body.get("fcf_billions"),
                    fcf_growth=body.get("fcf_growth", 6), discount=body.get("discount", 15),
                    shares_billions=body.get("shares_billions", 1.0), net_debt_billions=body.get("net_debt_billions", 0.0),
                ))
            if self.path == "/api/reason/match":
                return self._send_json(rt["reasoner"].reason_mega_pick(
                    game_name=body.get("game_name", "Match"), votes=body.get("votes", {}),
                    bubble_data=body.get("bubble_data"), n_paths=body.get("n_paths", 5),
                ))
            if self.path == "/api/jackpot/pro13":
                fixtures = _build_default_mega17()
                slip = rt["picker"].pick_all(fixtures, auto_enrich=rt["allow_network"])
                rows = [{"id": g["id"], "match": f"{g['home']} vs {g['away']}", "pick": slip["details"][g["id"]]["pick"], "confidence": slip["details"][g["id"]]["confidence"], "votes_4": slip["details"][g["id"]].get("votes_4", {})} for g in fixtures]
                return self._send_json({"code_str": slip["code_str"], "rows": rows, "doubles": slip["doubles"]})
            if self.path == "/api/nse/eval":
                return self._send_json(rt["nse"].evaluate_equity_ui(
                    ticker=body.get("ticker", "EQTY.NR"), entry=body.get("entry", 99),
                    stop=body.get("stop", 90), target=body.get("target", 134),
                    raw_prob=body.get("raw_prob", 0.69), total_kes=body.get("total_kes", 1500000.0),
                ))
            if self.path == "/api/mm/ingest_text":
                return self._send_json(rt["mm"].ingest_text(body.get("text", ""), source=body.get("source", "ui")))
            return self._send_json({"error": "Unknown endpoint"}, code=404)
        except Exception as exc:
            return self._send_json({"error": f"{type(exc).__name__}: {exc}"}, code=500)


class ReusableTCPServer(socketserver.ThreadingMixIn, http.server.HTTPServer):
    allow_reuse_address = True
    daemon_threads = True


def _pick_free_port(host, preferred_port):
    for p in [preferred_port] + list(range(preferred_port + 1, preferred_port + 20)):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind((host, p))
                return p
            except OSError:
                continue
    return preferred_port


def _wait_for_server(url, timeout=8.0):
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with urllib.request.urlopen(url + "api/health", timeout=1.0) as r:
                if r.status == 200:
                    return True
        except Exception:
            time.sleep(0.15)
    return False


def _launch_android_kivy_webview(url):
    """Render the local HTTP UI inside a native Android WebView via Kivy + PyJNIus."""
    try:
        from kivy.app import App
        from kivy.clock import Clock
        from kivy.uix.label import Label
        from kivy.uix.widget import Widget

        class QuantAPKApp(App):
            def build(self):
                self._status = Label(text="Starting Quant Master v5.9...", halign="center")
                Clock.schedule_once(self._attach_webview, 0.2)
                return self._status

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
                        settings = wv.getSettings()
                        settings.setJavaScriptEnabled(True)
                        settings.setDomStorageEnabled(True)
                        settings.setDatabaseEnabled(True)
                        settings.setLoadWithOverviewMode(True)
                        settings.setUseWideViewPort(True)
                        wv.setWebViewClient(WebViewClient())
                        wv.loadUrl(url)
                        params = LayoutParams(LayoutParams.MATCH_PARENT, LayoutParams.MATCH_PARENT)
                        activity.addContentView(wv, params)

                    _create()
                except Exception as exc:
                    self._status.text = f"Quant Master v5.9 running at:\n{url}\n\nOpen in Chrome if WebView failed:\n{exc}"

        QuantAPKApp().run()
        return True
    except Exception:
        return False


def serve_app(host="127.0.0.1", port=8765, open_browser=False, allow_network=True, start_bubble_scheduler=True):
    rt = get_runtime(allow_network=allow_network)
    if start_bubble_scheduler:
        rt["bubble_updater"].start_daily_auto(hour=18, minute=0)
    actual_port = _pick_free_port(host, int(port))
    server = ReusableTCPServer((host, actual_port), QuantAppHandler)
    url = f"http://{host}:{actual_port}/"
    print(f"Quant Master v{__VERSION__} running at {url} (data_dir={DATA_DIR}, network={'ON' if allow_network else 'OFF'})")

    if _is_android_runtime():
        t = threading.Thread(target=server.serve_forever, daemon=True)
        t.start()
        _wait_for_server(url, timeout=8.0)
        if _launch_android_kivy_webview(url):
            rt["bubble_updater"].stop()
            server.shutdown()
            server.server_close()
            return
        try:
            webbrowser.open(url)
            t.join()
        except KeyboardInterrupt:
            pass
        finally:
            rt["bubble_updater"].stop()
            server.server_close()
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


def main():
    parser = argparse.ArgumentParser(description=f"Quant Master & Sports Jackpot v{__VERSION__}")
    parser.add_argument("--host", default="127.0.0.1", help="Server bind host")
    parser.add_argument("--port", type=int, default=8765, help="Server bind port")
    parser.add_argument("--no-browser", action="store_true", help="Do not auto-open browser")
    parser.add_argument("--offline", action="store_true", help="Disable live internet fetching")
    args = parser.parse_args()

    serve_app(
        host=args.host,
        port=args.port,
        open_browser=(not args.no_browser),
        allow_network=(not args.offline),
        start_bubble_scheduler=True,
    )


if __name__ == "__main__":
    main()