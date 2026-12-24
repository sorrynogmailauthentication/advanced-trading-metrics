"""
Локальные графики RVOL по минутному объёму из rvol_volume.sqlite.

Три графика на тикер:
  1. RVOL последних 5 минут к тем же 5 минутам за 90 предыдущих сессий
  2. то же за 14 предыдущих сессий
  3. RVOL с начала сессии (09:30) до текущей минуты к тому же интервалу
     за 90 предыдущих сессий

Неполные дни, кроме сегодняшнего дня ET, в расчёт базы не входят.

Запуск:  uvicorn rvol_app:app --reload --port 8787
Открыть: http://127.0.0.1:8787/t/NVDA

В Excel:
  =ГИПЕРССЫЛКА("http://127.0.0.1:8787/t/"&L2&"?day="&ТЕКСТ(СЕГОДНЯ(),"YYYY-MM-DD"))
"""
from __future__ import annotations

import sqlite3
import subprocess
import sys
import threading
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Optional
from zoneinfo import ZoneInfo

from fastapi import FastAPI, Query
from fastapi.responses import HTMLResponse, JSONResponse

APP_DIR = Path(__file__).resolve().parent
DB_PATH = APP_DIR / "rvol_volume.sqlite"
EXPORT_SCRIPT = APP_DIR / "export_rvol_volume_db.py"
EXPORT_LOG = APP_DIR / "rvol_today_export.log"

ET = ZoneInfo("America/New_York")
FULL_DAY_BARS = 390
SESSION_MINUTES = 390
FIVE_MIN = 5
BASE_90 = 90
BASE_14 = 14

app = FastAPI(title="RVOL volume")
REFRESH_MS = 5_000
WINDOW_MINUTES = 60
DAY_STORAGE_KEY = "rvol_selected_day"

_export_lock = threading.Lock()
_export_proc: subprocess.Popen | None = None
_export_started: str | None = None


def _today_et() -> date:
    return datetime.now(ET).date()


def _connect() -> sqlite3.Connection:
    return sqlite3.connect(f"file:{DB_PATH.as_posix()}?mode=ro", uri=True)


def _minute_labels() -> list[str]:
    start = datetime(2000, 1, 1, 9, 30)
    return [(start + timedelta(minutes=i)).strftime("%H:%M") for i in range(SESSION_MINUTES)]


LABELS = _minute_labels()
MINUTE_INDEX = {label: i for i, label in enumerate(LABELS)}


def _parse_day(value: Optional[str]) -> Optional[date]:
    if not value:
        return None
    try:
        return date.fromisoformat(value.strip()[:10])
    except ValueError:
        return None


def list_tickers() -> list[str]:
    if not DB_PATH.exists():
        return []
    with _connect() as conn:
        rows = conn.execute(
            "SELECT DISTINCT symbol FROM minute_volume ORDER BY symbol"
        ).fetchall()
    return [r[0] for r in rows]


def _load_days(symbol: str) -> dict[str, list[Optional[float]]]:
    """session_date -> объём по 390 минутам; пропуск минуты = None."""
    days: dict[str, list[Optional[float]]] = {}
    with _connect() as conn:
        rows = conn.execute(
            """
            SELECT session_date, minute, volume
            FROM minute_volume
            WHERE symbol = ?
            ORDER BY session_date, minute
            """,
            (symbol,),
        )
        for session_date, minute, volume in rows:
            idx = MINUTE_INDEX.get(minute)
            if idx is None:
                continue
            series = days.get(session_date)
            if series is None:
                series = [None] * SESSION_MINUTES
                days[session_date] = series
            series[idx] = float(volume)
    return days


def _bar_count(series: list[Optional[float]]) -> int:
    return sum(1 for v in series if v is not None)


def _usable_baseline_day(day: str, series: list[Optional[float]], today: date) -> bool:
    if day == today.isoformat():
        return _bar_count(series) > 0
    return _bar_count(series) >= FULL_DAY_BARS


def _window_sum(series: list[Optional[float]], start: int, end: int) -> Optional[float]:
    total = 0.0
    seen = False
    for i in range(start, end + 1):
        v = series[i]
        if v is None:
            continue
        total += v
        seen = True
    return total if seen else None


def _ratio(current: Optional[float], baseline: list[float]) -> Optional[float]:
    if current is None or not baseline:
        return None
    avg = sum(baseline) / len(baseline)
    if avg <= 0:
        return None
    return current / avg


def _series_for_day(symbol: str, selected: date) -> dict:
    days = _load_days(symbol)
    today = _today_et()
    selected_key = selected.isoformat()
    current = days.get(selected_key)

    prior_keys = [
        day
        for day in sorted(days)
        if day < selected_key and _usable_baseline_day(day, days[day], today)
    ]
    base90 = [days[day] for day in prior_keys[-BASE_90:]]
    base14 = [days[day] for day in prior_keys[-BASE_14:]]

    rvol_5_90: list[Optional[float]] = []
    rvol_5_14: list[Optional[float]] = []
    rvol_session: list[Optional[float]] = []
    labels: list[str] = []

    if current is not None:
        last = max((i for i, v in enumerate(current) if v is not None), default=-1)
        for i in range(last + 1):
            labels.append(LABELS[i])
            start5 = max(0, i - FIVE_MIN + 1)
            cur5 = _window_sum(current, start5, i) if current[i] is not None else None
            cur_cum = _window_sum(current, 0, i) if current[i] is not None else None

            hist5_90 = [
                s for s in (_window_sum(day, start5, i) for day in base90) if s is not None
            ]
            hist5_14 = [
                s for s in (_window_sum(day, start5, i) for day in base14) if s is not None
            ]
            hist_cum = [
                s for s in (_window_sum(day, 0, i) for day in base90) if s is not None
            ]
            rvol_5_90.append(_ratio(cur5, hist5_90))
            rvol_5_14.append(_ratio(cur5, hist5_14))
            rvol_session.append(_ratio(cur_cum, hist_cum))

    return {
        "ticker": symbol,
        "day": selected_key,
        "labels": labels,
        "rvol_5_90": rvol_5_90,
        "rvol_5_14": rvol_5_14,
        "rvol_session": rvol_session,
        "baseline_90": len(base90),
        "baseline_14": len(base14),
        "bars": _bar_count(current) if current is not None else 0,
    }


def adjacent_day(symbol: str, selected: date, direction: int) -> Optional[str]:
    days = sorted(set(_load_days(symbol)) | set(_price_days(symbol)))
    key = selected.isoformat()
    if direction < 0:
        prev = [d for d in days if d < key]
        return prev[-1] if prev else None
    nxt = [d for d in days if d > key]
    return nxt[0] if nxt else None


def _latest_day(symbol: str) -> Optional[str]:
    days = sorted(_load_days(symbol))
    return days[-1] if days else None


def _load_prices(symbol: str) -> dict[str, list[Optional[tuple[float, float, float, float]]]]:
    """session_date -> OHLC по 390 минутам; пропуск минуты = None."""
    days: dict[str, list[Optional[tuple[float, float, float, float]]]] = {}
    with _connect() as conn:
        rows = conn.execute(
            """
            SELECT session_date, minute, open, high, low, close
            FROM minute_price
            WHERE symbol = ?
            ORDER BY session_date, minute
            """,
            (symbol,),
        )
        for session_date, minute, open_, high, low, close in rows:
            idx = MINUTE_INDEX.get(minute)
            if idx is None:
                continue
            series = days.get(session_date)
            if series is None:
                series = [None] * SESSION_MINUTES
                days[session_date] = series
            series[idx] = (float(open_), float(high), float(low), float(close))
    return days


def _price_days(symbol: str) -> list[str]:
    return sorted(_load_prices(symbol))


def _latest_price_day(symbol: str) -> Optional[str]:
    days = _price_days(symbol)
    return days[-1] if days else None


def _pct(price: float, open_: float) -> float:
    return (price / open_ - 1.0) * 100.0


def _full_price_day(series: list[Optional[tuple[float, float, float, float]]]) -> bool:
    return sum(1 for bar in series if bar is not None) >= FULL_DAY_BARS


def _five_min_green(series: list[Optional[tuple[float, float, float, float]]]) -> dict:
    """First six 5-minute candles. Green means the candle close is above its open."""
    greens = 0
    complete = 0
    for block in range(6):
        start = block * 5
        end = start + 4
        first = next((series[i] for i in range(start, end + 1) if series[i] is not None), None)
        last = next((series[i] for i in range(end, start - 1, -1) if series[i] is not None), None)
        if first is None or last is None or series[end] is None:
            break
        complete += 1
        if last[3] > first[0]:
            greens += 1
    if complete < 6:
        tone = "pending"
    elif greens >= 4:
        tone = "green"
    elif greens == 3:
        tone = "neutral"
    else:
        tone = "red"
    return {"green": greens, "complete": complete, "tone": tone}


def _break_side(broke_up: bool, broke_down: bool) -> str:
    if broke_up and broke_down:
        return "both"
    if broke_up:
        return "up"
    if broke_down:
        return "down"
    return "none"


def _price_indicators(symbol: str, selected: date) -> dict:
    days = _load_prices(symbol)
    selected_key = selected.isoformat()
    current = days.get(selected_key)
    empty = {
        "ticker": symbol,
        "day": selected_key,
        "labels": [],
        "pct": [],
        "upper": [],
        "lower": [],
        "candles": [],
        "error": f"no {symbol} prices for this day",
    }
    if not current or current[0] is None:
        return empty

    prior_keys = [day for day in sorted(days) if day < selected_key]
    if not prior_keys:
        empty["error"] = f"no previous {symbol} session"
        return empty
    prev_key = prior_keys[-1]
    prev = days[prev_key]
    prev_bars = [bar for bar in prev if bar is not None]
    if not prev_bars:
        empty["error"] = f"no previous {symbol} session"
        return empty

    day_open = current[0][0]
    prev_close = prev_bars[-1][3]
    prev_high = max(bar[1] for bar in prev_bars)
    prev_low = min(bar[2] for bar in prev_bars)
    half_range = (prev_high - prev_low) / 2.0
    line_up = day_open + half_range
    line_down = day_open - half_range
    upper_anchor = max(prev_close, day_open)
    lower_anchor = min(prev_close, day_open)

    full_prior = [
        day for day in prior_keys if _full_price_day(days[day])
    ][-BASE_14:]

    last = max((i for i, bar in enumerate(current) if bar is not None), default=-1)
    labels: list[str] = []
    pct: list[Optional[float]] = []
    upper: list[Optional[float]] = []
    lower: list[Optional[float]] = []
    candles: list[Optional[dict]] = []
    broke_range_up = False
    broke_range_down = False
    broke_band_up = False
    broke_band_down = False

    for i in range(last + 1):
        labels.append(LABELS[i])
        bar = current[i]
        samples = []
        for day in full_prior:
            hist = days[day]
            if hist[0] is None or hist[i] is None:
                continue
            samples.append(abs(_pct(hist[i][3], hist[0][0])))
        band = (sum(samples) / len(samples)) if samples else None
        if band is None:
            upper.append(None)
            lower.append(None)
        else:
            upper.append(_pct(upper_anchor, day_open) + band)
            lower.append(_pct(lower_anchor, day_open) - band)

        if bar is None:
            pct.append(None)
            candles.append(None)
            continue
        open_, high, low, close = bar
        pct.append(_pct(close, day_open))
        candles.append({"o": open_, "h": high, "l": low, "c": close})
        if high >= line_up:
            broke_range_up = True
        if low <= line_down:
            broke_range_down = True
        if upper[i] is not None and _pct(high, day_open) >= upper[i]:
            broke_band_up = True
        if lower[i] is not None and _pct(low, day_open) <= lower[i]:
            broke_band_down = True

    return {
        "ticker": symbol,
        "day": selected_key,
        "prev_day": prev_key,
        "labels": labels,
        "pct": pct,
        "upper": upper,
        "lower": lower,
        "candles": candles,
        "open": day_open,
        "prev_close": prev_close,
        "prev_high": prev_high,
        "prev_low": prev_low,
        "line_up": line_up,
        "line_down": line_down,
        "baseline_14": len(full_prior),
        "green": _five_min_green(current),
        "range_break": _break_side(broke_range_up, broke_range_down),
        "band_break": _break_side(broke_band_up, broke_band_down),
    }


INDEX_HTML = """<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>RVOL</title>
<style>
  body{font:16px/1.1 system-ui;margin:6px;background:#111;color:#ddd}
  a{color:#8ab4f8;font-weight:600;text-decoration:none}
  a:hover{text-decoration:underline}
  button{background:#2a2a2a;color:#ddd;border:1px solid #444;border-radius:3px;padding:2px 8px;cursor:pointer;font:inherit;line-height:1.1}
  .toolbar{display:flex;align-items:center;gap:8px;margin:0 0 4px}
  table{border-collapse:collapse;margin:0;width:max-content}
  th,td{border:1px solid #333;padding:0 4px;text-align:left;vertical-align:middle;line-height:1;box-sizing:border-box;width:1%;white-space:nowrap}
  th{background:#1c1c1c;color:#bbb;font-weight:600}
  tbody tr:nth-child(even){background:#161616}
  tbody tr:hover{background:#1e1e1e}
  tr.hidden{display:none}
  td.hide-cell{width:1%;white-space:nowrap}
  button.hide{padding:0 6px;font-size:0.9em;line-height:1;height:auto}
  button.hide:hover{background:#3a3a3a;color:#fff}
  #export-status{color:#aaa}
  #hidden-status{color:#888}
  #break-day{color:#aaa}
  label.brk{display:inline-flex;align-items:center;gap:4px;color:#888}
  label.brk input{pointer-events:none;width:1em;height:1em;margin:0}
  label.brk.up{color:#22c55e}
  label.brk.down{color:#ef4444}
  label.brk.both{color:#f59e0b}
  label.brk.missing{color:#666}
</style></head>
<body>
<div class="toolbar">
  <button type="button" id="export-today">Загрузить объём за сегодня</button>
  <button type="button" id="unhide-all">Показать все</button>
  <span id="export-status"></span>
  <span id="hidden-status"></span>
  <span id="break-day"></span>
</div>
<table>
  <thead>
    <tr>
      <th>Hide</th>
      <th>Ticker</th>
      <th>Yesterday range</th>
      <th>% bands</th>
    </tr>
  </thead>
  <tbody id="tickers">__LINKS__</tbody>
</table>
<script>
  const KEY = "__KEY__";
  const HIDDEN_KEY = "rvol_hidden_tickers";
  function todayStr() {
    const d = new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  const saved = localStorage.getItem(KEY) || todayStr();
  for (const a of document.querySelectorAll('a.tlink')) {
    a.href = '/t/' + encodeURIComponent(a.dataset.ticker) + '?day=' + encodeURIComponent(saved);
  }

  function loadHidden() {
    try {
      const arr = JSON.parse(localStorage.getItem(HIDDEN_KEY) || '[]');
      return new Set(Array.isArray(arr) ? arr : []);
    } catch (e) {
      return new Set();
    }
  }
  function saveHidden(hidden) {
    try { localStorage.setItem(HIDDEN_KEY, JSON.stringify([...hidden])); } catch (e) {}
  }
  function fitTable() {
    const rows = [...document.querySelectorAll('#tickers tr[data-ticker]')];
    const head = document.querySelector('thead tr');
    for (const row of [head, ...rows]) row.style.height = '';
    for (const cell of document.querySelectorAll('th, td')) cell.style.height = '';
    document.body.style.fontSize = '';
    for (const btn of document.querySelectorAll('button.hide')) btn.style.height = '';
    const visible = rows.filter(row => !row.classList.contains('hidden'));
    if (!visible.length) return;
    const last = visible[visible.length - 1];
    if (last.getBoundingClientRect().bottom <= window.innerHeight - 2 && document.documentElement.scrollHeight <= window.innerHeight + 1) return;
    const top = head.getBoundingClientRect().top;
    const rowH = Math.max(12, Math.floor((window.innerHeight - top - 6) / (visible.length + 1)));
    let fontPx = Math.min(16, Math.max(11, rowH - 3));
    const overflows = () => visible[visible.length - 1].getBoundingClientRect().bottom > window.innerHeight - 2 || document.documentElement.scrollHeight > window.innerHeight + 1;
    while (fontPx >= 11) {
      document.body.style.fontSize = fontPx + 'px';
      if (!overflows()) break;
      fontPx -= 1;
    }
  }
  function applyHidden() {
    const hidden = loadHidden();
    let count = 0;
    for (const row of document.querySelectorAll('#tickers tr[data-ticker]')) {
      const isHidden = hidden.has(row.dataset.ticker);
      row.classList.toggle('hidden', isHidden);
      if (isHidden) count++;
    }
    document.getElementById('hidden-status').textContent = count ? 'скрыто: ' + count : '';
    document.getElementById('unhide-all').disabled = count === 0;
    for (const btn of document.querySelectorAll('button.hide')) btn.style.height = '';
    fitTable();
  }
  for (const btn of document.querySelectorAll('button.hide')) {
    btn.addEventListener('click', () => {
      const hidden = loadHidden();
      hidden.add(btn.dataset.ticker);
      saveHidden(hidden);
      applyHidden();
    });
  }
  document.getElementById('unhide-all').addEventListener('click', () => {
    saveHidden(new Set());
    applyHidden();
  });
  applyHidden();
  window.addEventListener('resize', fitTable);
  function breakLabel(kind, side) {
    if (side === 'missing') return kind + ': no prices';
    if (side === 'up') return kind + ': up';
    if (side === 'down') return kind + ': down';
    if (side === 'both') return kind + ': both';
    return kind + ': no';
  }
  function applyBreaks(payload) {
    const day = payload.day || '';
    document.getElementById('break-day').textContent = day ? 'breaks for ' + day : '';
    const byTicker = {};
    for (const row of payload.tickers || []) byTicker[row.ticker] = row;
    for (const tr of document.querySelectorAll('#tickers tr[data-ticker]')) {
      const row = byTicker[tr.dataset.ticker] || { range_break: 'missing', band_break: 'missing' };
      for (const kind of ['range', 'band']) {
        const side = row[kind + '_break'] || 'missing';
        const label = tr.querySelector('label.brk.' + kind);
        if (!label) continue;
        label.className = 'brk ' + kind + ' ' + side;
        label.querySelector('input').checked = side === 'up' || side === 'down' || side === 'both';
        label.querySelector('span').textContent = breakLabel(kind === 'range' ? 'range' : 'bands', side);
      }
    }
  }
  fetch('/api/breaks').then(r => r.json()).then(applyBreaks).catch(() => {
    document.getElementById('break-day').textContent = 'breaks unavailable';
  });
  __EXPORT_JS__
</script>
</body></html>"""


EXPORT_JS = """
  const exportBtn = document.getElementById('export-today');
  const exportStatus = document.getElementById('export-status');
  async function pollExport() {
    try {
      const r = await fetch('/api/export-today');
      const j = await r.json();
      if (j.running) {
        exportBtn.disabled = true;
        exportStatus.textContent = 'идёт загрузка за сегодня…';
        setTimeout(pollExport, 2000);
      } else {
        exportBtn.disabled = false;
        if (j.returncode == null) exportStatus.textContent = j.message || '';
        else if (j.returncode === 0) {
          exportStatus.textContent = 'загрузка за сегодня завершена';
          if (typeof refresh === 'function') refresh();
        } else {
          exportStatus.textContent = 'загрузка завершилась с ошибкой, код ' + j.returncode + '. ' + (j.tail || '');
        }
      }
    } catch (e) {
      exportStatus.textContent = 'не удалось проверить загрузку';
    }
  }
  exportBtn.addEventListener('click', async () => {
    exportBtn.disabled = true;
    exportStatus.textContent = 'запуск…';
    try {
      const r = await fetch('/api/export-today', {method: 'POST'});
      const j = await r.json();
      exportStatus.textContent = j.message || '';
    } catch (e) {
      exportStatus.textContent = 'не удалось запустить загрузку';
    }
    pollExport();
  });
  pollExport();
"""


TICKER_HTML = r"""<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>__TICKER__ RVOL</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4"></script>
  <style>
    * { margin: 0; padding: 0; box-sizing: border-box; }
    html, body { width: 100%; height: 100%; overflow: hidden; background: #111; color: #ccc; }
    body { font: 12px/1.2 system-ui, sans-serif; }
    #wrap {
      width: 440px; height: 100%;
      display: flex; flex-direction: column;
      padding: 2px 6px 4px 2px;
    }
    .toolbar {
      flex: 0 0 22px;
      display: flex; align-items: center; gap: 4px;
      padding: 0 2px 2px 2px;
    }
    .toolbar a.home { color: #8ab4f8; text-decoration: none; font-size: 11px; margin-right: 4px; }
    .toolbar button {
      background: #2a2a2a; color: #ccc; border: 1px solid #444;
      height: 18px; line-height: 16px; cursor: pointer;
      border-radius: 3px; font-size: 11px; padding: 0 5px;
    }
    .toolbar button:hover { background: #3a3a3a; color: #fff; }
    .toolbar button:disabled { opacity: 0.45; cursor: default; }
    #day {
      background: #1a1a1a; color: #ddd; border: 1px solid #444;
      border-radius: 3px; height: 18px; font: 11px system-ui; padding: 0 4px; color-scheme: dark;
    }
    #export-status { color: #888; font-size: 10px; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; }
    #flags { flex: 0 0 auto; display: flex; flex-direction: column; gap: 2px; padding: 2px 2px 4px; }
    .flag { display: flex; align-items: center; gap: 6px; font-size: 11px; color: #bbb; }
    .flag input { pointer-events: none; }
    .flag.green { color: #22c55e; }
    .flag.red { color: #ef4444; }
    .flag.neutral, .flag.pending, .flag.none { color: #aaa; }
    .flag.both { color: #f59e0b; }
    .pane { flex: 1 1 0; min-height: 0; display: flex; flex-direction: column; }
    .head { display: flex; justify-content: space-between; align-items: baseline; flex: 0 0 16px; padding: 0 2px; }
    .sym { font-weight: 700; color: #eee; font-size: 12px; }
    .meta { color: #aaa; font-size: 11px; }
    .box { flex: 1 1 auto; min-height: 0; position: relative; }
    canvas { width: 100% !important; height: 100% !important; cursor: grab; touch-action: none; user-select: none; }
    canvas.dragging { cursor: grabbing; }
    #hbar { flex: 0 0 14px; margin: 2px 2px 0 28px; overflow-x: auto; overflow-y: hidden; background: #1a1a1a; }
    #hbar::-webkit-scrollbar { height: 10px; }
    #hbar::-webkit-scrollbar-track { background: #1a1a1a; }
    #hbar::-webkit-scrollbar-thumb { background: #555; border-radius: 5px; }
    #hbar-inner { height: 1px; width: 100%; }
  </style>
</head>
<body>
  <div id="wrap">
    <div class="toolbar">
      <a class="home" href="/" title="All tickers">← all</a>
      <button type="button" id="prev-day" title="Previous day" style="width:22px">‹</button>
      <input type="date" id="day" value="__DAY__">
      <button type="button" id="next-day" title="Next day" style="width:22px">›</button>
      <button type="button" id="export-today" title="python export_rvol_volume_db.py --today">Сегодня</button>
      <span id="export-status"></span>
    </div>
    <div id="flags">
      <label class="flag pending" id="flag-green"><input type="checkbox" disabled><span>First 6 × 5m: …</span></label>
      <label class="flag none" id="flag-range"><input type="checkbox" disabled><span>Half of prior range: …</span></label>
      <label class="flag none" id="flag-band"><input type="checkbox" disabled><span>% bands: …</span></label>
    </div>
    <div class="pane">
      <div class="head"><span class="sym">__TICKER__ · % from open</span><span class="meta" id="meta-p0">…</span></div>
      <div class="box"><canvas id="p0"></canvas></div>
    </div>
    <div class="pane">
      <div class="head"><span class="sym">__TICKER__ · 1 min</span><span class="meta" id="meta-p1">…</span></div>
      <div class="box"><canvas id="p1"></canvas></div>
    </div>
    <div class="pane">
      <div class="head"><span class="sym">__TICKER__ · 5 мин / 14 сессий</span><span class="meta" id="meta-1">…</span></div>
      <div class="box"><canvas id="c1"></canvas></div>
    </div>
    <div class="pane">
      <div class="head"><span class="sym">__TICKER__ · с начала сессии / 90 сессий</span><span class="meta" id="meta-2">…</span></div>
      <div class="box"><canvas id="c2"></canvas></div>
    </div>
    <div id="hbar"><div id="hbar-inner"></div></div>
  </div>
  <script>
    const TICKER = __TICKER_JSON__;
    const DAY_KEY = "__KEY__";
    const HAS_URL_DAY = __HAS_URL_DAY__;
    const REFRESH_MS = __REFRESH_MS__;
    const WINDOW = __WINDOW__;
    const Y_DEFAULT_MAX = 3;
    const Y_HEADROOM = 1.05;
    const MIN_RANGE = 8;
    let followLive = true;
    let initialView = true;
    let pointCount = 0;
    let hoverIdx = null;
    // Перекрестие в стиле TradingView: вертикаль общая для трёх графиков,
    // горизонталь только на графике под курсором.
    const cross = { active: null, index: null, y: null };
    const metaExtra = { 'meta-1': '', 'meta-2': '' };

    function drawAxisLabel(ctx, text, cx, cy) {
      ctx.font = '11px system-ui, sans-serif';
      const w = ctx.measureText(text).width + 8;
      const h = 16;
      let x = cx - w / 2;
      let y = cy - h / 2;
      x = Math.max(0, Math.min(x, ctx.canvas.clientWidth - w));
      y = Math.max(0, Math.min(y, ctx.canvas.clientHeight - h));
      ctx.fillStyle = '#363a45';
      ctx.fillRect(x, y, w, h);
      ctx.fillStyle = '#d1d4dc';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(text, x + w / 2, y + h / 2 + 0.5);
    }

    const crosshairPlugin = {
      id: 'tvCrosshair',
      afterDraw(chart) {
        if (cross.index == null || !chart.chartArea) return;
        const area = chart.chartArea;
        const xScale = chart.scales.x;
        const yScale = chart.scales.y;
        const px = xScale.getPixelForValue(cross.index);
        if (!Number.isFinite(px) || px < area.left - 1 || px > area.right + 1) return;
        const ctx = chart.ctx;
        ctx.save();
        ctx.strokeStyle = '#9598a1';
        ctx.lineWidth = 1;
        ctx.setLineDash([4, 4]);
        ctx.beginPath();
        ctx.moveTo(Math.round(px) + 0.5, area.top);
        ctx.lineTo(Math.round(px) + 0.5, area.bottom);
        ctx.stroke();

        const hovered = chart === cross.active;
        let py = null;
        if (hovered && cross.y != null && cross.y >= area.top && cross.y <= area.bottom) {
          py = cross.y;
          ctx.beginPath();
          ctx.moveTo(area.left, Math.round(py) + 0.5);
          ctx.lineTo(area.right, Math.round(py) + 0.5);
          ctx.stroke();
        }
        ctx.setLineDash([]);

        const label = chart.data.labels && chart.data.labels[cross.index];
        if (label != null) {
          drawAxisLabel(ctx, String(label), px, area.bottom + (chart.height - area.bottom) / 2);
        }
        // Значение RVOL в минуте под курсором — сверху, на вертикальной линии,
        // в том же виде, что и время снизу.
        const point = chart.data.datasets[0] && chart.data.datasets[0].data[cross.index];
        const suffix = chart.canvas.id === 'p0' ? '%' : '';
        const valueText = point != null && Number.isFinite(Number(point)) ? Number(point).toFixed(2) + suffix : '—';
        drawAxisLabel(ctx, valueText, px, area.top / 2);
        ctx.restore();
      }
    };
    Chart.register(crosshairPlugin);

    function redrawCrosshair() {
      for (const c of charts) c.draw();
    }

    function updateHoverMeta() {
      rvolCharts.forEach((c) => {
        const id = 'meta-' + c.canvas.id.slice(1);
        const arr = c.data.datasets[0].data || [];
        let value = null;
        if (cross.index != null && arr[cross.index] != null && Number.isFinite(arr[cross.index])) {
          value = arr[cross.index];
        } else {
          value = lastFinite(arr);
        }
        setMeta(id, value, metaExtra[id]);
      });
      const pct = priceCharts[0].data.datasets[0].data || [];
      const close = priceCharts[1].data.datasets[0].data || [];
      const pctVal = cross.index != null && pct[cross.index] != null ? pct[cross.index] : lastFinite(pct);
      const closeVal = cross.index != null && close[cross.index] != null ? close[cross.index] : lastFinite(close);
      document.getElementById('meta-p0').textContent = pctVal == null ? '—' : Number(pctVal).toFixed(2) + '%';
      document.getElementById('meta-p1').textContent = closeVal == null ? '—' : Number(closeVal).toFixed(2);
    }

    function clearCrosshair() {
      cross.active = null;
      cross.index = null;
      cross.y = null;
      hoverIdx = null;
      updateHoverMeta();
      redrawCrosshair();
    }

    function onCrosshairMove(chart, e) {
      const rect = chart.canvas.getBoundingClientRect();
      const x = e.clientX - rect.left;
      const y = e.clientY - rect.top;
      const area = chart.chartArea;
      if (!area || x < area.left || x > area.right || y < area.top || y > area.bottom || pointCount <= 0) {
        if (cross.index != null) clearCrosshair();
        return;
      }
      let idx = Math.round(chart.scales.x.getValueForPixel(x));
      idx = clamp(idx, 0, pointCount - 1);
      cross.active = chart;
      cross.index = idx;
      cross.y = y;
      hoverIdx = idx;
      updateHoverMeta();
      redrawCrosshair();
    }
    let syncingBar = false;
    let refreshTimer = null;
    const hbar = document.getElementById('hbar');
    const hbarInner = document.getElementById('hbar-inner');
    const dayInput = document.getElementById('day');
    const prevBtn = document.getElementById('prev-day');
    const nextBtn = document.getElementById('next-day');

    function todayStr() {
      const d = new Date();
      return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
    }
    function isToday() {
      return (dayInput.value || todayStr()) === todayStr();
    }
    function persistDay(day) {
      try { localStorage.setItem(DAY_KEY, day); } catch (e) {}
      const url = new URL(window.location.href);
      url.searchParams.set('day', day);
      history.replaceState(null, '', url);
    }
    function resolveInitialDay() {
      if (HAS_URL_DAY && dayInput.value) return dayInput.value;
      try {
        const saved = localStorage.getItem(DAY_KEY);
        if (saved) return saved;
      } catch (e) {}
      return __LATEST_JSON__ || todayStr();
    }
    const bootDay = resolveInitialDay();
    dayInput.value = bootDay;
    persistDay(bootDay);

    async function shiftDay(delta) {
      const cur = dayInput.value || todayStr();
      try {
        const r = await fetch('/api/t/' + encodeURIComponent(TICKER) + '/adjacent?day=' + encodeURIComponent(cur) + '&dir=' + (delta < 0 ? 'prev' : 'next'));
        if (r.ok) {
          const j = await r.json();
          if (j.day) {
            dayInput.value = j.day;
            onDayChange();
          }
        }
      } catch (e) {}
    }
    function onDayChange() {
      initialView = true;
      followLive = true;
      persistDay(dayInput.value || todayStr());
      refresh();
      scheduleRefresh();
    }
    dayInput.addEventListener('change', onDayChange);
    prevBtn.addEventListener('click', () => shiftDay(-1));
    nextBtn.addEventListener('click', () => shiftDay(1));

    function clamp(v, a, b) { return Math.max(a, Math.min(b, v)); }

    function makeChart(canvasId, color) {
      return new Chart(document.getElementById(canvasId), {
        type: 'line',
        data: { labels: [], datasets: [{ data: [], borderColor: color, backgroundColor: color, borderWidth: 1.5, pointRadius: 0, pointHoverRadius: 3, tension: 0, spanGaps: false }] },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          animation: false,
          layout: { padding: { top: 18, right: 6, left: 2, bottom: 0 } },
          onHover: (evt, elements) => {
            if (elements && elements.length) hoverIdx = elements[0].index;
            else if (evt && evt.x != null && charts[0].scales.x) {
              const v = charts[0].scales.x.getValueForPixel(evt.x);
              hoverIdx = Number.isFinite(v) ? Math.round(v) : null;
            }
          },
          plugins: {
            legend: { display: false },
            tooltip: { enabled: false }
          },
          scales: {
            x: { min: 0, max: WINDOW - 1, ticks: { color: '#888', font: { size: 10 }, maxRotation: 0, autoSkip: true, maxTicksLimit: 8 }, grid: { display: false } },
            y: { min: 0, max: Y_DEFAULT_MAX, beginAtZero: true, ticks: { color: '#bbb', font: { size: 11, weight: '600' }, maxTicksLimit: 5, padding: 4,
              callback: (v) => Number(v).toFixed(v < 10 ? 1 : 0) }, grid: { color: '#2a2a2a' } }
          }
        }
      });
    }

    let candles = [];
    const candlePlugin = {
      id: 'priceCandles',
      afterDatasetsDraw(chart) {
        if (chart.canvas.id !== 'p1' || !chart.chartArea) return;
        const area = chart.chartArea;
        const xScale = chart.scales.x;
        const yScale = chart.scales.y;
        const ctx = chart.ctx;
        const span = Math.max(1, Number(xScale.max) - Number(xScale.min));
        const slot = (area.right - area.left) / span;
        const width = Math.max(1, Math.min(7, slot * 0.62));
        ctx.save();
        ctx.beginPath();
        ctx.rect(area.left, area.top, area.right - area.left, area.bottom - area.top);
        ctx.clip();
        for (let i = 0; i < candles.length; i++) {
          const bar = candles[i];
          if (!bar) continue;
          const px = xScale.getPixelForValue(i);
          if (px < area.left - width || px > area.right + width) continue;
          const up = bar.c >= bar.o;
          ctx.strokeStyle = up ? '#22c55e' : '#ef4444';
          ctx.fillStyle = up ? '#22c55e' : '#ef4444';
          ctx.beginPath();
          ctx.moveTo(Math.round(px) + 0.5, yScale.getPixelForValue(bar.h));
          ctx.lineTo(Math.round(px) + 0.5, yScale.getPixelForValue(bar.l));
          ctx.stroke();
          const top = yScale.getPixelForValue(Math.max(bar.o, bar.c));
          const bot = yScale.getPixelForValue(Math.min(bar.o, bar.c));
          ctx.fillRect(px - width / 2, top, width, Math.max(1, bot - top));
        }
        ctx.restore();
      }
    };
    Chart.register(candlePlugin);

    function priceChart(canvasId, datasets) {
      return new Chart(document.getElementById(canvasId), {
        type: 'line',
        data: { labels: [], datasets },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          animation: false,
          layout: { padding: { top: 18, right: 6, left: 2, bottom: 0 } },
          plugins: { legend: { display: false }, tooltip: { enabled: false } },
          scales: {
            x: { min: 0, max: WINDOW - 1, ticks: { color: '#888', font: { size: 10 }, maxRotation: 0, autoSkip: true, maxTicksLimit: 8 }, grid: { display: false } },
            y: { ticks: { color: '#bbb', font: { size: 11, weight: '600' }, maxTicksLimit: 5, padding: 4, callback: (v) => Number(v).toFixed(2) }, grid: { color: '#2a2a2a' } }
          }
        }
      });
    }

    const priceCharts = [
      priceChart('p0', [
        { data: [], borderColor: '#f59e0b', borderWidth: 1.5, pointRadius: 0, tension: 0, spanGaps: false },
        { data: [], borderColor: '#22c55e', borderWidth: 1, pointRadius: 0, tension: 0, spanGaps: false },
        { data: [], borderColor: '#ef4444', borderWidth: 1, pointRadius: 0, tension: 0, spanGaps: false }
      ]),
      priceChart('p1', [
        { data: [], borderColor: 'transparent', borderWidth: 0, pointRadius: 0, tension: 0 },
        { data: [], borderColor: '#22c55e', borderWidth: 1, borderDash: [4, 3], pointRadius: 0, tension: 0 },
        { data: [], borderColor: '#ef4444', borderWidth: 1, borderDash: [4, 3], pointRadius: 0, tension: 0 }
      ])
    ];
    const rvolCharts = [
      makeChart('c1', '#3b82f6'),
      makeChart('c2', '#22c55e')
    ];
    const charts = priceCharts.concat(rvolCharts);

    let drag = null;
    function onPanDown(chart, e) {
      if (e.button !== 0 || pointCount <= 0) return;
      const { min, size } = viewRange();
      drag = { chart, pointerId: e.pointerId, startX: e.clientX, startMin: min, size };
      chart.canvas.classList.add('dragging');
      chart.canvas.setPointerCapture(e.pointerId);
      e.preventDefault();
    }
    function onPanMove(chart, e) {
      if (drag && drag.chart === chart && drag.pointerId === e.pointerId) {
        const area = chart.chartArea;
        const width = area ? Math.max(1, area.right - area.left) : Math.max(1, chart.canvas.clientWidth);
        const shift = -((e.clientX - drag.startX) / width) * drag.size;
        setView(drag.startMin + shift, drag.startMin + shift + drag.size);
      }
      onCrosshairMove(chart, e);
    }
    function onPanUp(chart, e) {
      if (!drag || drag.chart !== chart || drag.pointerId !== e.pointerId) return;
      drag = null;
      chart.canvas.classList.remove('dragging');
      if (chart.canvas.hasPointerCapture(e.pointerId)) chart.canvas.releasePointerCapture(e.pointerId);
    }
    for (const c of charts) {
      c.canvas.addEventListener('pointerdown', (e) => onPanDown(c, e));
      c.canvas.addEventListener('pointermove', (e) => onPanMove(c, e));
      c.canvas.addEventListener('pointerup', (e) => onPanUp(c, e));
      c.canvas.addEventListener('pointercancel', (e) => onPanUp(c, e));
      c.canvas.addEventListener('pointerleave', () => { if (!drag) clearCrosshair(); });
    }

    function viewRange() {
      const x = charts[0].options.scales.x;
      let min = Number(x.min);
      let max = Number(x.max);
      if (!Number.isFinite(min)) min = 0;
      if (!Number.isFinite(max)) max = Math.max(0, pointCount - 1);
      return { min, max, size: Math.max(1, max - min) };
    }
    function setView(min, max, updateBar = true) {
      if (pointCount <= 0) {
        for (const c of charts) { c.options.scales.x.min = 0; c.options.scales.x.max = WINDOW - 1; }
        applyYScales();
        if (updateBar) syncScrollbar();
        for (const c of charts) c.update('none');
        return;
      }
      const last = pointCount - 1;
      let size = Math.max(MIN_RANGE - 1, max - min);
      size = Math.min(size, Math.max(0, last));
      min = clamp(min, 0, Math.max(0, last - size));
      max = min + size;
      for (const c of charts) { c.options.scales.x.min = min; c.options.scales.x.max = max; }
      followLive = isToday() && max >= last - 0.51;
      applyYScales();
      if (updateBar) syncScrollbar();
      for (const c of charts) c.update('none');
    }
    function showLastHour() {
      if (pointCount <= 0) { setView(0, WINDOW - 1); return; }
      if (pointCount <= WINDOW) setView(0, pointCount - 1);
      else setView(pointCount - WINDOW, pointCount - 1);
    }
    function syncScrollbar() {
      if (syncingBar) return;
      const { min, size } = viewRange();
      const last = Math.max(0, pointCount - 1);
      const viewW = hbar.clientWidth || 1;
      const total = Math.max(size + 1, last + 1);
      const contentW = Math.max(viewW, Math.round(viewW * total / (size + 1)));
      syncingBar = true;
      hbarInner.style.width = contentW + 'px';
      const maxScroll = Math.max(0, contentW - viewW);
      const maxStart = Math.max(0, last - size);
      hbar.scrollLeft = maxStart <= 0 ? 0 : (min / maxStart) * maxScroll;
      syncingBar = false;
    }
    function lastFinite(arr) {
      for (let i = arr.length - 1; i >= 0; i--) {
        if (arr[i] != null && Number.isFinite(arr[i])) return arr[i];
      }
      return null;
    }
    function visibleMax(arr) {
      const { min, max } = viewRange();
      const i0 = Math.max(0, Math.floor(min));
      const i1 = Math.min(arr.length - 1, Math.ceil(max));
      let m = 0;
      for (let i = i0; i <= i1; i++) {
        const v = arr[i];
        if (v != null && Number.isFinite(v) && v > m) m = v;
      }
      return m;
    }
    function visibleExtent(chart) {
      const { min, max } = viewRange();
      const i0 = Math.max(0, Math.floor(min));
      const i1 = Math.min(Math.max(0, pointCount - 1), Math.ceil(max));
      let lo = Infinity, hi = -Infinity;
      const consider = (v) => {
        if (v == null || !Number.isFinite(Number(v))) return;
        const n = Number(v);
        if (n < lo) lo = n;
        if (n > hi) hi = n;
      };
      if (chart.canvas.id === 'p1') {
        for (let i = i0; i <= i1; i++) {
          const bar = candles[i];
          if (!bar) continue;
          consider(bar.l); consider(bar.h);
        }
        consider(chart.data.datasets[1].data[0]);
        consider(chart.data.datasets[2].data[0]);
      } else {
        for (const ds of chart.data.datasets) {
          for (let i = i0; i <= i1; i++) consider(ds.data[i]);
        }
      }
      if (!Number.isFinite(lo) || !Number.isFinite(hi)) return { min: 0, max: 1 };
      if (lo === hi) { lo -= 0.1; hi += 0.1; }
      const pad = (hi - lo) * 0.08;
      return { min: lo - pad, max: hi + pad };
    }
    function applyYScales() {
      for (const c of rvolCharts) {
        const arr = c.data.datasets[0].data || [];
        const m = visibleMax(arr);
        c.options.scales.y.min = 0;
        c.options.scales.y.max = m > Y_DEFAULT_MAX ? m * Y_HEADROOM : Y_DEFAULT_MAX;
      }
      for (const c of priceCharts) {
        const ext = visibleExtent(c);
        c.options.scales.y.min = ext.min;
        c.options.scales.y.max = ext.max;
      }
    }
    function onWheel(e) {
      e.preventDefault();
      if (pointCount <= 0) return;
      const { min, max, size } = viewRange();
      const last = pointCount - 1;
      const focus = clamp(hoverIdx != null ? hoverIdx : Math.round((min + max) / 2), 0, last);
      const factor = e.deltaY < 0 ? 0.85 : 1.18;
      let newSize = clamp(size * factor, MIN_RANGE - 1, Math.max(MIN_RANGE - 1, last));
      const rel = size <= 0 ? 0.5 : (focus - min) / size;
      const newMin = focus - rel * newSize;
      setView(newMin, newMin + newSize);
    }
    for (const id of ['p0', 'p1', 'c1', 'c2']) {
      document.getElementById(id).addEventListener('wheel', onWheel, { passive: false });
    }
    hbar.addEventListener('scroll', () => {
      if (syncingBar) return;
      const { size } = viewRange();
      const last = Math.max(0, pointCount - 1);
      const maxStart = Math.max(0, last - size);
      const maxScroll = Math.max(0, hbar.scrollWidth - hbar.clientWidth);
      const start = maxScroll <= 0 ? 0 : (hbar.scrollLeft / maxScroll) * maxStart;
      setView(start, start + size, false);
    });

    function setMeta(id, value, extra) {
      const text = value == null ? '—' : value.toFixed(2);
      document.getElementById(id).textContent = extra ? text + ' · ' + extra : text;
    }

    function setFlag(id, tone, checked, text) {
      const el = document.getElementById(id);
      el.className = 'flag ' + tone;
      el.querySelector('input').checked = checked;
      el.querySelector('span').textContent = text;
    }
    function breakText(side) {
      if (side === 'up') return 'broke up';
      if (side === 'down') return 'broke down';
      if (side === 'both') return 'broke up and down';
      return 'did not break';
    }
    function applyFlags(j) {
      if (!j || j.error) {
        setFlag('flag-green', 'pending', false, 'First 6 × 5m: no prices');
        setFlag('flag-range', 'none', false, 'Half of prior range: no prices');
        setFlag('flag-band', 'none', false, '% bands: no prices');
        return;
      }
      const g = j.green || {};
      const greenText = 'First 6 × 5m green: ' + (g.green == null ? '—' : g.green) + '/' + (g.complete || 0);
      setFlag('flag-green', g.tone || 'pending', g.tone === 'green', greenText);
      const range = j.range_break || 'none';
      const rangeTone = range === 'up' ? 'green' : range === 'down' ? 'red' : range;
      setFlag('flag-range', rangeTone, range !== 'none', 'Half of prior range: ' + breakText(range));
      const band = j.band_break || 'none';
      const bandTone = band === 'up' ? 'green' : band === 'down' ? 'red' : band;
      setFlag('flag-band', bandTone, band !== 'none', '% bands: ' + breakText(band));
    }
    function applyPrices(j) {
      const labels = (j && j.labels) || [];
      candles = (j && j.candles) || [];
      priceCharts[0].data.labels = labels;
      priceCharts[0].data.datasets[0].data = ((j && j.pct) || []).map(v => v == null ? null : Number(v));
      priceCharts[0].data.datasets[1].data = ((j && j.upper) || []).map(v => v == null ? null : Number(v));
      priceCharts[0].data.datasets[2].data = ((j && j.lower) || []).map(v => v == null ? null : Number(v));
      const closes = candles.map(bar => bar ? Number(bar.c) : null);
      const up = labels.map(() => j && j.line_up != null ? Number(j.line_up) : null);
      const down = labels.map(() => j && j.line_down != null ? Number(j.line_down) : null);
      priceCharts[1].data.labels = labels;
      priceCharts[1].data.datasets[0].data = closes;
      priceCharts[1].data.datasets[1].data = up;
      priceCharts[1].data.datasets[2].data = down;
      applyFlags(j);
      return labels.length;
    }

    async function refresh() {
      const day = dayInput.value || todayStr();
      const prev = viewRange();
      let rvolLabels = 0;
      let priceLabels = 0;
      try {
        const r = await fetch('/api/t/' + encodeURIComponent(TICKER) + '?day=' + encodeURIComponent(day));
        if (!r.ok) throw new Error('api');
        const j = await r.json();
        const labels = j.labels || [];
        const series = [j.rvol_5_14 || [], j.rvol_session || []].map(
          arr => arr.map(v => (v == null ? null : Number(v)))
        );
        rvolLabels = labels.length;
        rvolCharts.forEach((c, i) => {
          c.data.labels = labels;
          c.data.datasets[0].data = series[i];
        });
        metaExtra['meta-1'] = (j.baseline_14 || 0) + ' дн.';
        metaExtra['meta-2'] = (j.baseline_90 || 0) + ' дн.';
      } catch (e) {
        for (const id of ['meta-1', 'meta-2']) document.getElementById(id).textContent = 'err';
      }
      try {
        const r = await fetch('/api/t/' + encodeURIComponent(TICKER) + '/prices?day=' + encodeURIComponent(day));
        const j = r.ok ? await r.json() : { error: 'api' };
        priceLabels = applyPrices(j);
      } catch (e) {
        priceLabels = applyPrices({ error: 'api' });
        document.getElementById('meta-p0').textContent = 'err';
        document.getElementById('meta-p1').textContent = 'err';
      }
      pointCount = Math.max(rvolLabels, priceLabels);
      const last = Math.max(0, pointCount - 1);
      if (initialView || !pointCount) {
        showLastHour();
        initialView = false;
      } else if (followLive && isToday()) {
        const size = Math.min(Math.max(prev.size, MIN_RANGE - 1), last);
        setView(last - size, last);
      } else {
        setView(prev.min, prev.min + prev.size);
      }
      applyYScales();
      for (const c of charts) c.update('none');
      syncScrollbar();
      updateHoverMeta();
      redrawCrosshair();
    }
    function scheduleRefresh() {
      if (refreshTimer) clearInterval(refreshTimer);
      refreshTimer = null;
      if (!isToday()) return;
      refreshTimer = setInterval(() => {
        if (document.hidden) return;
        refresh();
      }, REFRESH_MS);
    }
    document.addEventListener('visibilitychange', () => {
      if (!document.hidden && isToday()) refresh();
    });
    __EXPORT_JS__
    refresh();
    scheduleRefresh();
  </script>
</body>
</html>"""


QQQ_HTML = r"""<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <title>QQQ</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4"></script>
  <style>
    * { margin: 0; padding: 0; box-sizing: border-box; }
    html, body { width: 100%; height: 100%; overflow: hidden; background: #111; color: #ccc; }
    body { font: 12px/1.2 system-ui, sans-serif; }
    #wrap { width: 440px; height: 100%; display: flex; flex-direction: column; padding: 2px 6px 4px 2px; }
    .toolbar { flex: 0 0 22px; display: flex; align-items: center; gap: 4px; padding: 0 2px 2px 2px; }
    .toolbar a.home { color: #8ab4f8; text-decoration: none; font-size: 11px; margin-right: 4px; }
    .toolbar button { background: #2a2a2a; color: #ccc; border: 1px solid #444; height: 18px; line-height: 16px; cursor: pointer; border-radius: 3px; font-size: 11px; padding: 0 5px; }
    .toolbar button:hover { background: #3a3a3a; color: #fff; }
    .toolbar button:disabled { opacity: 0.45; cursor: default; }
    #day { background: #1a1a1a; color: #ddd; border: 1px solid #444; border-radius: 3px; height: 18px; font: 11px system-ui; padding: 0 4px; color-scheme: dark; }
    #export-status { color: #888; font-size: 10px; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; }
    #flags { flex: 0 0 auto; display: flex; flex-direction: column; gap: 2px; padding: 2px 2px 4px; }
    .flag { display: flex; align-items: center; gap: 6px; font-size: 11px; color: #bbb; }
    .flag input { pointer-events: none; }
    .flag.green { color: #22c55e; }
    .flag.red { color: #ef4444; }
    .flag.neutral, .flag.pending, .flag.none { color: #aaa; }
    .flag.both { color: #f59e0b; }
    .pane { flex: 1 1 0; min-height: 0; display: flex; flex-direction: column; }
    .head { display: flex; justify-content: space-between; align-items: baseline; flex: 0 0 16px; padding: 0 2px; }
    .sym { font-weight: 700; color: #eee; font-size: 12px; }
    .meta { color: #aaa; font-size: 11px; }
    .box { flex: 1 1 auto; min-height: 0; position: relative; }
    canvas { width: 100% !important; height: 100% !important; cursor: grab; touch-action: none; user-select: none; }
    canvas.dragging { cursor: grabbing; }
    #hbar { flex: 0 0 14px; margin: 2px 2px 0 28px; overflow-x: auto; overflow-y: hidden; background: #1a1a1a; }
    #hbar::-webkit-scrollbar { height: 10px; }
    #hbar::-webkit-scrollbar-track { background: #1a1a1a; }
    #hbar::-webkit-scrollbar-thumb { background: #555; border-radius: 5px; }
    #hbar-inner { height: 1px; width: 100%; }
  </style>
</head>
<body>
  <div id="wrap">
    <div class="toolbar">
      <a class="home" href="/" title="All tickers">← all</a>
      <button type="button" id="prev-day" title="Previous day" style="width:22px">‹</button>
      <input type="date" id="day" value="__DAY__">
      <button type="button" id="next-day" title="Next day" style="width:22px">›</button>
      <button type="button" id="export-today" title="python export_rvol_volume_db.py --today">Сегодня</button>
      <span id="export-status"></span>
    </div>
    <div id="flags">
      <label class="flag pending" id="flag-green"><input type="checkbox" disabled><span>First 6 × 5m: …</span></label>
      <label class="flag none" id="flag-range"><input type="checkbox" disabled><span>Half of prior range: …</span></label>
      <label class="flag none" id="flag-band"><input type="checkbox" disabled><span>% bands: …</span></label>
    </div>
    <div class="pane">
      <div class="head"><span class="sym">QQQ · % from open</span><span class="meta" id="meta-0">…</span></div>
      <div class="box"><canvas id="c0"></canvas></div>
    </div>
    <div class="pane">
      <div class="head"><span class="sym">QQQ · 1 min</span><span class="meta" id="meta-1">…</span></div>
      <div class="box"><canvas id="c1"></canvas></div>
    </div>
    <div id="hbar"><div id="hbar-inner"></div></div>
  </div>
  <script>
    const DAY_KEY = "__KEY__";
    const HAS_URL_DAY = __HAS_URL_DAY__;
    const REFRESH_MS = __REFRESH_MS__;
    const WINDOW = __WINDOW__;
    const MIN_RANGE = 8;
    let followLive = true;
    let initialView = true;
    let pointCount = 0;
    let hoverIdx = null;
    let candles = [];
    const cross = { active: null, index: null, y: null };
    let syncingBar = false;
    let refreshTimer = null;
    const hbar = document.getElementById('hbar');
    const hbarInner = document.getElementById('hbar-inner');
    const dayInput = document.getElementById('day');
    const prevBtn = document.getElementById('prev-day');
    const nextBtn = document.getElementById('next-day');

    function todayStr() {
      const d = new Date();
      return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
    }
    function isToday() { return (dayInput.value || todayStr()) === todayStr(); }
    function persistDay(day) {
      try { localStorage.setItem(DAY_KEY, day); } catch (e) {}
      const url = new URL(window.location.href);
      url.searchParams.set('day', day);
      history.replaceState(null, '', url);
    }
    function resolveInitialDay() {
      if (HAS_URL_DAY && dayInput.value) return dayInput.value;
      try {
        const saved = localStorage.getItem(DAY_KEY);
        if (saved) return saved;
      } catch (e) {}
      return __LATEST_JSON__ || todayStr();
    }
    const bootDay = resolveInitialDay();
    dayInput.value = bootDay;
    persistDay(bootDay);

    async function shiftDay(delta) {
      const cur = dayInput.value || todayStr();
      try {
        const r = await fetch('/api/t/QQQ/adjacent?day=' + encodeURIComponent(cur) + '&dir=' + (delta < 0 ? 'prev' : 'next'));
        if (r.ok) {
          const j = await r.json();
          if (j.day) { dayInput.value = j.day; onDayChange(); }
        }
      } catch (e) {}
    }
    function onDayChange() {
      initialView = true;
      followLive = true;
      persistDay(dayInput.value || todayStr());
      refresh();
      scheduleRefresh();
    }
    dayInput.addEventListener('change', onDayChange);
    prevBtn.addEventListener('click', () => shiftDay(-1));
    nextBtn.addEventListener('click', () => shiftDay(1));
    function clamp(v, a, b) { return Math.max(a, Math.min(b, v)); }

    function drawAxisLabel(ctx, text, cx, cy) {
      ctx.font = '11px system-ui, sans-serif';
      const w = ctx.measureText(text).width + 8;
      const h = 16;
      let x = cx - w / 2;
      let y = cy - h / 2;
      x = Math.max(0, Math.min(x, ctx.canvas.clientWidth - w));
      y = Math.max(0, Math.min(y, ctx.canvas.clientHeight - h));
      ctx.fillStyle = '#363a45';
      ctx.fillRect(x, y, w, h);
      ctx.fillStyle = '#d1d4dc';
      ctx.textAlign = 'center';
      ctx.textBaseline = 'middle';
      ctx.fillText(text, x + w / 2, y + h / 2 + 0.5);
    }

    const candlePlugin = {
      id: 'qqqCandles',
      afterDatasetsDraw(chart) {
        if (chart.canvas.id !== 'c1' || !chart.chartArea) return;
        const area = chart.chartArea;
        const xScale = chart.scales.x;
        const yScale = chart.scales.y;
        const ctx = chart.ctx;
        const span = Math.max(1, Number(xScale.max) - Number(xScale.min));
        const slot = (area.right - area.left) / span;
        const width = Math.max(1, Math.min(7, slot * 0.62));
        ctx.save();
        ctx.beginPath();
        ctx.rect(area.left, area.top, area.right - area.left, area.bottom - area.top);
        ctx.clip();
        for (let i = 0; i < candles.length; i++) {
          const bar = candles[i];
          if (!bar) continue;
          const px = xScale.getPixelForValue(i);
          if (px < area.left - width || px > area.right + width) continue;
          const up = bar.c >= bar.o;
          ctx.strokeStyle = up ? '#22c55e' : '#ef4444';
          ctx.fillStyle = up ? '#22c55e' : '#ef4444';
          ctx.beginPath();
          ctx.moveTo(Math.round(px) + 0.5, yScale.getPixelForValue(bar.h));
          ctx.lineTo(Math.round(px) + 0.5, yScale.getPixelForValue(bar.l));
          ctx.stroke();
          const top = yScale.getPixelForValue(Math.max(bar.o, bar.c));
          const bot = yScale.getPixelForValue(Math.min(bar.o, bar.c));
          ctx.fillRect(px - width / 2, top, width, Math.max(1, bot - top));
        }
        ctx.restore();
      }
    };

    const crosshairPlugin = {
      id: 'tvCrosshair',
      afterDraw(chart) {
        if (cross.index == null || !chart.chartArea) return;
        const area = chart.chartArea;
        const px = chart.scales.x.getPixelForValue(cross.index);
        if (!Number.isFinite(px) || px < area.left - 1 || px > area.right + 1) return;
        const ctx = chart.ctx;
        ctx.save();
        ctx.strokeStyle = '#9598a1';
        ctx.lineWidth = 1;
        ctx.setLineDash([4, 4]);
        ctx.beginPath();
        ctx.moveTo(Math.round(px) + 0.5, area.top);
        ctx.lineTo(Math.round(px) + 0.5, area.bottom);
        ctx.stroke();
        if (chart === cross.active && cross.y != null && cross.y >= area.top && cross.y <= area.bottom) {
          ctx.beginPath();
          ctx.moveTo(area.left, Math.round(cross.y) + 0.5);
          ctx.lineTo(area.right, Math.round(cross.y) + 0.5);
          ctx.stroke();
        }
        ctx.setLineDash([]);
        const label = chart.data.labels && chart.data.labels[cross.index];
        if (label != null) drawAxisLabel(ctx, String(label), px, area.bottom + (chart.height - area.bottom) / 2);
        const point = chart.data.datasets[0] && chart.data.datasets[0].data[cross.index];
        const digits = chart.canvas.id === 'c1' ? 2 : 2;
        const suffix = chart.canvas.id === 'c0' ? '%' : '';
        const valueText = point != null && Number.isFinite(Number(point)) ? Number(point).toFixed(digits) + suffix : '—';
        drawAxisLabel(ctx, valueText, px, area.top / 2);
        ctx.restore();
      }
    };
    Chart.register(candlePlugin, crosshairPlugin);

    function lineChart(canvasId, datasets, yFormat) {
      return new Chart(document.getElementById(canvasId), {
        type: 'line',
        data: { labels: [], datasets },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          animation: false,
          layout: { padding: { top: 18, right: 6, left: 2, bottom: 0 } },
          plugins: { legend: { display: false }, tooltip: { enabled: false } },
          scales: {
            x: { min: 0, max: WINDOW - 1, ticks: { color: '#888', font: { size: 10 }, maxRotation: 0, autoSkip: true, maxTicksLimit: 8 }, grid: { display: false } },
            y: { ticks: { color: '#bbb', font: { size: 11, weight: '600' }, maxTicksLimit: 5, padding: 4, callback: yFormat }, grid: { color: '#2a2a2a' } }
          }
        }
      });
    }

    const charts = [
      lineChart('c0', [
        { data: [], borderColor: '#f59e0b', borderWidth: 1.5, pointRadius: 0, tension: 0, spanGaps: false },
        { data: [], borderColor: '#22c55e', borderWidth: 1, pointRadius: 0, tension: 0, spanGaps: false },
        { data: [], borderColor: '#ef4444', borderWidth: 1, pointRadius: 0, tension: 0, spanGaps: false }
      ], (v) => Number(v).toFixed(2)),
      lineChart('c1', [
        { data: [], borderColor: 'transparent', borderWidth: 0, pointRadius: 0, tension: 0 },
        { data: [], borderColor: '#22c55e', borderWidth: 1, borderDash: [4, 3], pointRadius: 0, tension: 0 },
        { data: [], borderColor: '#ef4444', borderWidth: 1, borderDash: [4, 3], pointRadius: 0, tension: 0 }
      ], (v) => Number(v).toFixed(2))
    ];

    function redrawCrosshair() { for (const c of charts) c.draw(); }
    function lastFinite(arr) {
      for (let i = arr.length - 1; i >= 0; i--) {
        if (arr[i] != null && Number.isFinite(arr[i])) return arr[i];
      }
      return null;
    }
    function updateHoverMeta() {
      const pct = charts[0].data.datasets[0].data || [];
      const close = charts[1].data.datasets[0].data || [];
      const pctVal = cross.index != null && pct[cross.index] != null ? pct[cross.index] : lastFinite(pct);
      const closeVal = cross.index != null && close[cross.index] != null ? close[cross.index] : lastFinite(close);
      document.getElementById('meta-0').textContent = pctVal == null ? '—' : Number(pctVal).toFixed(2) + '%';
      document.getElementById('meta-1').textContent = closeVal == null ? '—' : Number(closeVal).toFixed(2);
    }
    function clearCrosshair() {
      cross.active = null; cross.index = null; cross.y = null; hoverIdx = null;
      updateHoverMeta();
      redrawCrosshair();
    }
    function onCrosshairMove(chart, e) {
      const rect = chart.canvas.getBoundingClientRect();
      const x = e.clientX - rect.left;
      const y = e.clientY - rect.top;
      const area = chart.chartArea;
      if (!area || x < area.left || x > area.right || y < area.top || y > area.bottom || pointCount <= 0) {
        if (cross.index != null) clearCrosshair();
        return;
      }
      let idx = Math.round(chart.scales.x.getValueForPixel(x));
      idx = clamp(idx, 0, pointCount - 1);
      cross.active = chart;
      cross.index = idx;
      cross.y = y;
      hoverIdx = idx;
      updateHoverMeta();
      redrawCrosshair();
    }
    let drag = null;
    function onPanDown(chart, e) {
      if (e.button !== 0 || pointCount <= 0) return;
      const { min, size } = viewRange();
      drag = { chart, pointerId: e.pointerId, startX: e.clientX, startMin: min, size };
      chart.canvas.classList.add('dragging');
      chart.canvas.setPointerCapture(e.pointerId);
      e.preventDefault();
    }
    function onPanMove(chart, e) {
      if (drag && drag.chart === chart && drag.pointerId === e.pointerId) {
        const area = chart.chartArea;
        const width = area ? Math.max(1, area.right - area.left) : Math.max(1, chart.canvas.clientWidth);
        const shift = -((e.clientX - drag.startX) / width) * drag.size;
        setView(drag.startMin + shift, drag.startMin + shift + drag.size);
      }
      onCrosshairMove(chart, e);
    }
    function onPanUp(chart, e) {
      if (!drag || drag.chart !== chart || drag.pointerId !== e.pointerId) return;
      drag = null;
      chart.canvas.classList.remove('dragging');
      if (chart.canvas.hasPointerCapture(e.pointerId)) chart.canvas.releasePointerCapture(e.pointerId);
    }
    for (const c of charts) {
      c.canvas.addEventListener('pointerdown', (e) => onPanDown(c, e));
      c.canvas.addEventListener('pointermove', (e) => onPanMove(c, e));
      c.canvas.addEventListener('pointerup', (e) => onPanUp(c, e));
      c.canvas.addEventListener('pointercancel', (e) => onPanUp(c, e));
      c.canvas.addEventListener('pointerleave', () => { if (!drag) clearCrosshair(); });
    }

    function viewRange() {
      const x = charts[0].options.scales.x;
      let min = Number(x.min);
      let max = Number(x.max);
      if (!Number.isFinite(min)) min = 0;
      if (!Number.isFinite(max)) max = Math.max(0, pointCount - 1);
      return { min, max, size: Math.max(1, max - min) };
    }
    function visibleExtent(chart) {
      const { min, max } = viewRange();
      const i0 = Math.max(0, Math.floor(min));
      const i1 = Math.min(pointCount - 1, Math.ceil(max));
      let lo = Infinity, hi = -Infinity;
      const consider = (v) => {
        if (v == null || !Number.isFinite(v)) return;
        if (v < lo) lo = v;
        if (v > hi) hi = v;
      };
      if (chart.canvas.id === 'c1') {
        for (let i = i0; i <= i1; i++) {
          const bar = candles[i];
          if (!bar) continue;
          consider(bar.l); consider(bar.h);
        }
        consider(chart.data.datasets[1].data[0]);
        consider(chart.data.datasets[2].data[0]);
      } else {
        for (const ds of chart.data.datasets) {
          for (let i = i0; i <= i1; i++) consider(ds.data[i]);
        }
      }
      if (!Number.isFinite(lo) || !Number.isFinite(hi)) return { min: 0, max: 1 };
      if (lo === hi) { lo -= 0.1; hi += 0.1; }
      const pad = (hi - lo) * 0.08;
      return { min: lo - pad, max: hi + pad };
    }
    function applyYScales() {
      for (const c of charts) {
        const ext = visibleExtent(c);
        c.options.scales.y.min = ext.min;
        c.options.scales.y.max = ext.max;
      }
    }
    function setView(min, max, updateBar = true) {
      if (pointCount <= 0) {
        for (const c of charts) { c.options.scales.x.min = 0; c.options.scales.x.max = WINDOW - 1; }
        applyYScales();
        if (updateBar) syncScrollbar();
        for (const c of charts) c.update('none');
        return;
      }
      const last = pointCount - 1;
      let size = Math.max(MIN_RANGE - 1, max - min);
      size = Math.min(size, Math.max(0, last));
      min = clamp(min, 0, Math.max(0, last - size));
      max = min + size;
      for (const c of charts) { c.options.scales.x.min = min; c.options.scales.x.max = max; }
      followLive = isToday() && max >= last - 0.51;
      applyYScales();
      if (updateBar) syncScrollbar();
      for (const c of charts) c.update('none');
    }
    function showLastHour() {
      if (pointCount <= 0) { setView(0, WINDOW - 1); return; }
      if (pointCount <= WINDOW) setView(0, pointCount - 1);
      else setView(pointCount - WINDOW, pointCount - 1);
    }
    function syncScrollbar() {
      if (syncingBar) return;
      const { min, size } = viewRange();
      const last = Math.max(0, pointCount - 1);
      const viewW = hbar.clientWidth || 1;
      const total = Math.max(size + 1, last + 1);
      const contentW = Math.max(viewW, Math.round(viewW * total / (size + 1)));
      syncingBar = true;
      hbarInner.style.width = contentW + 'px';
      const maxScroll = Math.max(0, contentW - viewW);
      const maxStart = Math.max(0, last - size);
      hbar.scrollLeft = maxStart <= 0 ? 0 : (min / maxStart) * maxScroll;
      syncingBar = false;
    }
    function onWheel(e) {
      e.preventDefault();
      if (pointCount <= 0) return;
      const { min, max, size } = viewRange();
      const last = pointCount - 1;
      const focus = clamp(hoverIdx != null ? hoverIdx : Math.round((min + max) / 2), 0, last);
      const factor = e.deltaY < 0 ? 0.85 : 1.18;
      let newSize = clamp(size * factor, MIN_RANGE - 1, Math.max(MIN_RANGE - 1, last));
      const rel = size <= 0 ? 0.5 : (focus - min) / size;
      const newMin = focus - rel * newSize;
      setView(newMin, newMin + newSize);
    }
    for (const id of ['c0', 'c1']) {
      document.getElementById(id).addEventListener('wheel', onWheel, { passive: false });
    }
    hbar.addEventListener('scroll', () => {
      if (syncingBar) return;
      const { size } = viewRange();
      const last = Math.max(0, pointCount - 1);
      const maxStart = Math.max(0, last - size);
      const maxScroll = Math.max(0, hbar.scrollWidth - hbar.clientWidth);
      const start = maxScroll <= 0 ? 0 : (hbar.scrollLeft / maxScroll) * maxStart;
      setView(start, start + size, false);
    });

    function setFlag(id, tone, checked, text) {
      const el = document.getElementById(id);
      el.className = 'flag ' + tone;
      el.querySelector('input').checked = checked;
      el.querySelector('span').textContent = text;
    }
    function breakText(side) {
      if (side === 'up') return 'broke up';
      if (side === 'down') return 'broke down';
      if (side === 'both') return 'broke up and down';
      return 'did not break';
    }
    function applyFlags(j) {
      const g = j.green || {};
      const greenText = 'First 6 × 5m green: ' + (g.green == null ? '—' : g.green) + '/' + (g.complete || 0);
      setFlag('flag-green', g.tone || 'pending', g.tone === 'green', greenText);
      const range = j.range_break || 'none';
      const rangeTone = range === 'up' ? 'green' : range === 'down' ? 'red' : range;
      setFlag('flag-range', rangeTone, range !== 'none', 'Half of prior range: ' + breakText(range));
      const band = j.band_break || 'none';
      const bandTone = band === 'up' ? 'green' : band === 'down' ? 'red' : band;
      setFlag('flag-band', bandTone, band !== 'none', '% bands: ' + breakText(band));
    }

    async function refresh() {
      try {
        const day = dayInput.value || todayStr();
        const r = await fetch('/api/qqq?day=' + encodeURIComponent(day));
        if (!r.ok) throw new Error('api');
        const j = await r.json();
        if (j.error) throw new Error(j.error);
        const labels = j.labels || [];
        const prev = viewRange();
        pointCount = labels.length;
        candles = j.candles || [];
        charts[0].data.labels = labels;
        charts[0].data.datasets[0].data = (j.pct || []).map(v => v == null ? null : Number(v));
        charts[0].data.datasets[1].data = (j.upper || []).map(v => v == null ? null : Number(v));
        charts[0].data.datasets[2].data = (j.lower || []).map(v => v == null ? null : Number(v));
        const closes = candles.map(bar => bar ? Number(bar.c) : null);
        const up = labels.map(() => j.line_up == null ? null : Number(j.line_up));
        const down = labels.map(() => j.line_down == null ? null : Number(j.line_down));
        charts[1].data.labels = labels;
        charts[1].data.datasets[0].data = closes;
        charts[1].data.datasets[1].data = up;
        charts[1].data.datasets[2].data = down;
        const last = Math.max(0, pointCount - 1);
        if (initialView || !labels.length) {
          showLastHour();
          initialView = false;
        } else if (followLive && isToday()) {
          const size = Math.min(Math.max(prev.size, MIN_RANGE - 1), last);
          setView(last - size, last);
        } else {
          setView(prev.min, prev.min + prev.size);
        }
        applyYScales();
        for (const c of charts) c.update('none');
        syncScrollbar();
        applyFlags(j);
        updateHoverMeta();
        redrawCrosshair();
      } catch (e) {
        document.getElementById('meta-0').textContent = 'err';
        document.getElementById('meta-1').textContent = 'err';
      }
    }
    function scheduleRefresh() {
      if (refreshTimer) clearInterval(refreshTimer);
      refreshTimer = null;
      if (!isToday()) return;
      refreshTimer = setInterval(() => {
        if (document.hidden) return;
        refresh();
      }, REFRESH_MS);
    }
    document.addEventListener('visibilitychange', () => {
      if (!document.hidden && isToday()) refresh();
    });
    __EXPORT_JS__
    refresh();
    scheduleRefresh();
  </script>
</body>
</html>"""


def _export_status() -> dict:
    global _export_proc
    with _export_lock:
        proc = _export_proc
        if proc is None:
            return {"running": False, "returncode": None, "message": "", "started": None}
        code = proc.poll()
        tail = ""
        if code is not None and EXPORT_LOG.exists():
            try:
                lines = EXPORT_LOG.read_text(encoding="utf-8", errors="replace").strip().splitlines()
                tail = " | ".join(lines[-3:])
            except OSError:
                tail = ""
        return {
            "running": code is None,
            "returncode": code,
            "started": _export_started,
            "message": "идёт загрузка за сегодня…" if code is None else "",
            "tail": tail[-300:],
        }


@app.get("/", response_class=HTMLResponse)
def index():
    import html

    tickers = list_tickers()
    links = "".join(
        f'<tr data-ticker="{html.escape(t, quote=True)}">'
        f'<td class="hide-cell"><button type="button" class="hide" data-ticker="{html.escape(t, quote=True)}" title="Hide {html.escape(t, quote=True)}">Hide</button></td>'
        f'<td><a class="tlink" href="/t/{html.escape(t, quote=True)}" data-ticker="{html.escape(t, quote=True)}">{html.escape(t)}</a></td>'
        f'<td><label class="brk range missing"><input type="checkbox" disabled><span>range: …</span></label></td>'
        f'<td><label class="brk band missing"><input type="checkbox" disabled><span>bands: …</span></label></td>'
        f'</tr>'
        for t in tickers
    ) or '<tr><td colspan="4">(no tickers yet)</td></tr>'
    return (
        INDEX_HTML.replace("__LINKS__", links)
        .replace("__KEY__", DAY_STORAGE_KEY)
        .replace("__EXPORT_JS__", EXPORT_JS)
    )


@app.get("/t/{ticker}", response_class=HTMLResponse)
def ticker_chart(ticker: str, day: Optional[str] = Query(None)):
    import html
    import json

    ticker = ticker.strip().upper()
    parsed = _parse_day(day)
    selected = parsed or _today_et()
    latest_candidates = [d for d in (_latest_day(ticker), _latest_price_day(ticker)) if d]
    latest = max(latest_candidates) if latest_candidates else None
    if parsed is None and latest:
        selected = date.fromisoformat(latest)
    page = (
        TICKER_HTML.replace("__TICKER__", html.escape(ticker))
        .replace("__TICKER_JSON__", json.dumps(ticker))
        .replace("__DAY__", selected.isoformat())
        .replace("__KEY__", DAY_STORAGE_KEY)
        .replace("__HAS_URL_DAY__", "true" if parsed is not None else "false")
        .replace("__REFRESH_MS__", str(REFRESH_MS))
        .replace("__WINDOW__", str(WINDOW_MINUTES))
        .replace("__LATEST_JSON__", json.dumps(latest))
        .replace("__EXPORT_JS__", EXPORT_JS)
    )
    return page


def _break_day() -> date:
    today = _today_et()
    latest = None
    if DB_PATH.exists():
        with _connect() as conn:
            row = conn.execute("SELECT MAX(session_date) FROM minute_price").fetchone()
            if row and row[0]:
                latest = date.fromisoformat(row[0])
            has_today = conn.execute(
                "SELECT 1 FROM minute_price WHERE session_date = ? LIMIT 1",
                (today.isoformat(),),
            ).fetchone()
            if has_today:
                return today
    return latest or today


@app.get("/api/breaks")
def api_breaks(day: Optional[str] = Query(None)):
    selected = _parse_day(day) or _break_day()
    rows = []
    for ticker in list_tickers():
        try:
            info = _price_indicators(ticker, selected)
        except sqlite3.Error:
            info = {"error": "db"}
        if info.get("error"):
            rows.append({"ticker": ticker, "range_break": "missing", "band_break": "missing"})
        else:
            rows.append({
                "ticker": ticker,
                "range_break": info.get("range_break") or "none",
                "band_break": info.get("band_break") or "none",
            })
    return {"day": selected.isoformat(), "tickers": rows}


@app.get("/api/qqq")
def api_qqq(day: Optional[str] = Query(None)):
    return api_prices("QQQ", day)


@app.get("/api/t/{ticker}/prices")
def api_prices(ticker: str, day: Optional[str] = Query(None)):
    ticker = ticker.strip().upper()
    selected = _parse_day(day)
    if selected is None:
        latest = _latest_price_day(ticker) or _latest_day(ticker)
        selected = date.fromisoformat(latest) if latest else _today_et()
    if not DB_PATH.exists():
        return JSONResponse({"ticker": ticker, "error": "rvol_volume.sqlite not found"}, status_code=404)
    try:
        return _price_indicators(ticker, selected)
    except sqlite3.Error as e:
        return JSONResponse({"ticker": ticker, "error": str(e)}, status_code=500)


@app.get("/api/t/{ticker}")
def api_ticker(ticker: str, day: Optional[str] = Query(None)):
    ticker = ticker.strip().upper()
    selected = _parse_day(day)
    if selected is None:
        latest = _latest_day(ticker)
        selected = date.fromisoformat(latest) if latest else _today_et()
    if not DB_PATH.exists():
        return JSONResponse({"ticker": ticker, "error": "rvol_volume.sqlite не найден"}, status_code=404)
    return _series_for_day(ticker, selected)


@app.get("/api/t/{ticker}/adjacent")
def api_adjacent(
    ticker: str,
    day: str = Query(...),
    dir: str = Query("prev"),
):
    ticker = ticker.strip().upper()
    selected = _parse_day(day) or _today_et()
    direction = -1 if dir.strip().lower() in ("prev", "-1", "back") else 1
    found = adjacent_day(ticker, selected, direction)
    return {"ticker": ticker, "from": selected.isoformat(), "day": found}


@app.get("/api/export-today")
def export_today_status():
    return _export_status()


@app.post("/api/export-today")
def export_today_start():
    global _export_proc, _export_started
    with _export_lock:
        if _export_proc is not None and _export_proc.poll() is None:
            return {"running": True, "message": "загрузка за сегодня уже идёт"}
        if not EXPORT_SCRIPT.exists():
            return JSONResponse(
                {"running": False, "message": f"нет файла {EXPORT_SCRIPT.name}"},
                status_code=404,
            )
        log = open(EXPORT_LOG, "w", encoding="utf-8")
        try:
            _export_proc = subprocess.Popen(
                [sys.executable, str(EXPORT_SCRIPT), "--today"],
                cwd=str(APP_DIR),
                stdout=log,
                stderr=subprocess.STDOUT,
            )
        finally:
            log.close()
        _export_started = datetime.now().isoformat(timespec="seconds")
    return {"running": True, "message": "запущена загрузка объёма за сегодня"}
