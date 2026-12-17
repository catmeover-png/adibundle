#!/usr/bin/env python3
"""Бандл ADI (Ethereum) → Google Таблица и Excel.

  python bundle.py balances   — балансы ADI / USDC / ETH / WETH по кошелькам + ИТОГО + строка в «история балансов»
  python bundle.py history    — свопы (купил/продал, цена, пулы, комиссии в пулы), переводы (откуда/куда),
                                сводки по кошелькам, пулам и контрагентам
  python bundle.py all        — и то и другое

Настройки — переменные окружения (в GitHub — Settings → Secrets and variables → Actions):
  ALCHEMY_URL          https://eth-mainnet.g.alchemy.com/v2/<ключ>                    (обязательно)
  SPREADSHEET_ID       id Google Таблицы (из ссылки .../spreadsheets/d/<ID>/edit)     (для записи в таблицу)
  GOOGLE_CREDENTIALS   JSON сервисного аккаунта Google целиком                          (для записи в таблицу)
  FROM_DATE, TO_DATE   период для свопов и переводов, напр. 2026-12-01 / 2026-12-31 (пусто = вся история)
  TIMEZONE             часовой пояс для дат в таблице (по умолчанию UTC)

Кошельки берутся из листа «кошельки» таблицы (A — адрес, B — имя), а если таблица не подключена — из wallets.txt.
Метки для бирж и прочих адресов — лист «labels» (A — адрес, B — метка) или labels.csv.
"""
from __future__ import annotations

import csv
import glob
import gzip
import json
import os
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo

import requests

# ─────────────────────────── настройки ───────────────────────────
ALCHEMY_URL = os.environ.get("ALCHEMY_URL", "").strip()
SPREADSHEET_ID = os.environ.get("SPREADSHEET_ID", "").strip()
GOOGLE_CREDENTIALS = os.environ.get("GOOGLE_CREDENTIALS", "").strip()
FROM_DATE = os.environ.get("FROM_DATE", "").strip()
TO_DATE = os.environ.get("TO_DATE", "").strip()
TZ = ZoneInfo(os.environ.get("TIMEZONE", "").strip() or "UTC")
# Списки всех свопов и переводов (сотни тысяч строк) — только в Excel: в Google Таблице максимум 10 млн ячеек.
# В Google Таблицу идут итоги и сводки.
HERE = os.path.dirname(os.path.abspath(__file__))
CACHE_DIR = os.environ.get("CACHE_DIR") or os.path.join(HERE, "cache")
OUT_DIR = os.environ.get("OUT_DIR") or os.path.join(HERE, "output")

SH_WALLETS, SH_LABELS = "кошельки", "labels"
SH_BALANCES, SH_BAL_HIST = "балансы", "история балансов"
SH_SWAPS, SH_TRANSFERS, SH_SUMMARY = "свопы", "переводы", "по кошелькам"
SH_POOLS, SH_CPARTIES = "пулы", "контрагенты"
SH_DAILY, SH_TOTAL = "свопы по дням", "итог"
EXCEL_ONLY = {SH_SWAPS, SH_TRANSFERS}

# ─────────────────────────── токены и контракты (Ethereum) ───────────────────────────
ADI = "0x8b1484d57abbe239bb280661377363b03c89caea"
USDC = "0xa0b86991c6218b36c1d19d4a2e9eb0ce3606eb48"
WETH = "0xc02aaa39b223fe8d0a0e5c4f27ead9083c756cc2"
ETH = "eth"                                                   # нативный ETH
ZERO = "0x" + "0" * 40
COW_ETH = "0x" + "e" * 40                                     # так CoW обозначает нативный ETH

TRACKED = {ADI: ("ADI", 18), USDC: ("USDC", 6), WETH: ("WETH", 18), ETH: ("ETH", 18)}
TOK: dict[str, dict] = {a: {"sym": s, "dec": d} for a, (s, d) in TRACKED.items()}   # + токены из свопов

V4_POOL_MANAGER = "0x000000000004444c5dc75cb358380d2e3de08a90"
V4_POSITION_MGR = "0xbd216513d74c8cf14cf4747e6aaa6420ff64ee9e"
COW_SETTLEMENT = "0x9008d19f58aabd9ed0d60971565aa8510560ab41"

# ставка в миллионных: 3000 = 0.3%. Неизвестная V2-фабрика → 0.3%
V2_FACTORIES = {
    "0x5c69bee701ef814a2b6a3edd4b1652cb9cc5aa6f": ("Uniswap V2", 3000),
    "0xc0aee478e3658e2610c5f7a4a2e1777ce9e4f2ac": ("SushiSwap V2", 3000),
    "0x1097053fd2ea711dad45caccc45eff7548fcb362": ("PancakeSwap V2", 2500),
}
V3_FACTORIES = {
    "0x1f98431c8ad98523631ae4a59f267346ea31f984": "Uniswap V3",
    "0x0bfbcf9fa4f9c56b0f40a671ad40e0805a091865": "PancakeSwap V3",
    "0xbaceb8ec6b9355dfc0269c18bac9d6e2bdc29c4f": "SushiSwap V3",
}

T_TRANSFER = "0xddf252ad1be2c89b69c2b068fc378daa952ba7f163c4a11628f55a4df523b3ef"
T_DEPOSIT = "0xe1fffcc4923d04b559f4d29a8bfc6cda04eb5b0d3c460751c2402c5c5cc9109c"      # WETH wrap
T_WITHDRAWAL = "0x7fcf532c15f0a6db0bd6d0e038bea71d30d808c7d98cb3bf7268a95bf5081b65"   # WETH unwrap
T_SWAP_V2 = "0xd78ad95fa46c994b6551d0da85fc275fe613ce37657fb8d5e3d130840159d822"
T_SWAP_V3 = "0xc42079f94a6350d7e6235f29174924f928cc2ac818eb64fed8004e115fbcca67"
T_SWAP_PCS3 = "0x19b47279256b2a23a1665c810c8d55a1758940ee09377d4f8d26497a3577dc83"
T_SWAP_V4 = "0x40e9cecb9f5f1f1c5b9c97dec2917b7ee92e57ba5563708daca94dd84ad7112f"
T_COW_TRADE = "0xa07a543ab8a018198e99ca0184c93fe9050a79400a0a723441f84de1d972cc17"
T_V4_INIT = "0xdd466e674ea557f56295e2d0218a125ea4b4f0f6f3307b95f85e6110838d6438"
KEEP_TOPICS = {T_TRANSFER, T_DEPOSIT, T_WITHDRAWAL, T_SWAP_V2, T_SWAP_V3, T_SWAP_PCS3, T_SWAP_V4, T_COW_TRADE}

S_TOKEN0, S_TOKEN1, S_FEE, S_FACTORY = "0x0dfe1681", "0xd21220a7", "0xddca3f43", "0xc45a0155"
S_DECIMALS, S_SYMBOL, S_BALANCE_OF, S_POOL_KEYS = "0x313ce567", "0x95d89b41", "0x70a08231", "0x86b6be7d"

BATCH, THREADS = 50, 8


def log(*a):
    print(datetime.now().strftime("%H:%M:%S"), *a, flush=True)


# ─────────────────────────── RPC (Alchemy) ───────────────────────────
class RpcError(Exception):
    pass


_session = requests.Session()


def _post(payload):
    for attempt in range(8):
        try:
            r = _session.post(ALCHEMY_URL, json=payload, timeout=120)
        except requests.RequestException as e:
            log(f"  сеть: {e}, повтор")
            time.sleep(2 * (attempt + 1))
            continue
        if r.status_code == 200:
            return r.json()
        if r.status_code in (401, 403):
            raise RpcError(f"Alchemy не принял ключ (HTTP {r.status_code}). Проверь секрет ALCHEMY_URL "
                           "и что в приложении Alchemy включена сеть Ethereum Mainnet.")
        if r.status_code == 429 or r.status_code >= 500:
            time.sleep(2 * (attempt + 1))
            continue
        raise RpcError(f"Alchemy HTTP {r.status_code}: {r.text[:200]}")
    raise RpcError("Alchemy не отвечает (лимит запросов). Запусти ещё раз позже.")


RATE_RE = re.compile(r"rate|capacity|exceed|throughput|too many", re.I)


def rpc_batch(calls: list[tuple[str, list]], strict: bool = False, batch: int = BATCH) -> list:
    """[(method, params)] → результаты в том же порядке (None, если вызов вернул ошибку).
    strict — ошибка в любом вызове останавливает скрипт."""
    res: list = [None] * len(calls)
    errs: dict[int, str] = {}
    todo = list(range(len(calls)))
    for attempt in range(6):
        if not todo:
            break
        if attempt:
            time.sleep(1.5 * attempt)
        chunks = [todo[i:i + batch] for i in range(0, len(todo), batch)]

        def payload(ch):
            items = [{"jsonrpc": "2.0", "id": i, "method": calls[i][0], "params": calls[i][1]} for i in ch]
            return items[0] if batch == 1 else items

        with ThreadPoolExecutor(THREADS) as ex:
            replies = list(ex.map(lambda ch: _post(payload(ch)), chunks))
        retry = []
        for ch, rep in zip(chunks, replies):
            got = {x.get("id"): x for x in (rep if isinstance(rep, list) else [rep]) if isinstance(x, dict)}
            for i in ch:
                x = got.get(i)
                if x is not None and "result" in x:
                    res[i] = x["result"]
                    continue
                e = (x or {}).get("error") or (rep.get("error") if isinstance(rep, dict) else None)
                msg = str(e.get("message") if isinstance(e, dict) else e) if e else "нет ответа"
                if x is None or (isinstance(e, dict) and (e.get("code") == 429 or RATE_RE.search(msg))):
                    retry.append(i)
                else:
                    errs[i] = msg
        todo = retry
    for i in todo:
        errs[i] = "лимит запросов Alchemy"
    if strict and errs:
        i = next(iter(errs))
        raise RpcError(f"Alchemy: {calls[i][0]} — {errs[i]}")
    return res


# ─────────────────────────── мелочи ───────────────────────────
def words(data: str) -> list[str]:
    d = (data or "0x")[2:] if (data or "").startswith("0x") else (data or "")
    return [d[i:i + 64] for i in range(0, len(d) - 63, 64)]


def int256(w: str) -> int:
    v = int(w, 16)
    return v - (1 << 256) if v >= 1 << 255 else v


def num(v: int, dec: int) -> float:
    return v / 10 ** dec


def addr_t(topic: str) -> str:
    return "0x" + topic[-40:].lower()


def addr_r(res) -> str | None:
    return "0x" + res[-40:].lower() if res and len(res) >= 66 else None


def uint_r(res) -> int | None:
    return int(res[:66], 16) if res and res != "0x" else None


def str_r(res) -> str:
    if not res or res == "0x":
        return ""
    w = words(res)
    if len(w) >= 3:                                    # ABI string: offset, длина, данные
        n = int(w[1], 16)
        raw = bytes.fromhex("".join(w[2:])[:n * 2])
    else:                                              # bytes32
        raw = bytes.fromhex(w[0]).rstrip(b"\0") if w else b""
    return "".join(ch for ch in raw.decode("utf-8", "ignore") if ch.isprintable()).strip()


def pad(addr: str) -> str:
    return "0" * 24 + addr[2:].lower()


def asset_key(t: str) -> str:
    return ETH if t in (WETH, ETH) else t


def short(a) -> str:
    a = str(a or "")
    return a[:6] + "…" + a[-4:] if len(a) > 12 else a


def sym(t: str) -> str:
    return (TOK.get(t) or {}).get("sym") or short(t)


def dec(t: str) -> int:
    d = (TOK.get(t) or {}).get("dec")
    return 18 if d is None else d


def tx_link(h: str) -> str:
    return f'=HYPERLINK("https://etherscan.io/tx/{h}","{short(h)}")'


def rnd(x, n=6):
    return round(x or 0, n)


def fmt(x) -> str:
    if not x:
        return "0"
    return f"{x:,.2f}".replace(",", " ") if abs(x) >= 1 else f"{x:.6f}".rstrip("0")


def ts_str(ms: int) -> str:
    return datetime.fromtimestamp(ms / 1000, TZ).strftime("%Y-%m-%d %H:%M")


# ─────────────────────────── кэш ───────────────────────────
def load_json(name: str, default):
    p = os.path.join(CACHE_DIR, name)
    if not os.path.exists(p):
        return default
    with (gzip.open(p, "rt", encoding="utf-8") if p.endswith(".gz") else open(p, encoding="utf-8")) as f:
        return json.load(f)


def save_json(name: str, obj):
    os.makedirs(CACHE_DIR, exist_ok=True)
    p = os.path.join(CACHE_DIR, name)
    tmp = p + ".tmp"
    with (gzip.open(tmp, "wt", encoding="utf-8") if p.endswith(".gz") else open(tmp, "w", encoding="utf-8")) as f:
        json.dump(obj, f, separators=(",", ":"))
    os.replace(tmp, p)


# ─────────────────────────── кошельки и метки ───────────────────────────
ADDR_RE = re.compile(r"^0x[0-9a-f]{40}$")


def parse_wallets(rows) -> tuple[list[str], dict[str, str]]:
    lst, names = [], {}
    for r in rows:
        a = str(r[0] if r else "").strip().lower()
        if not ADDR_RE.match(a) or a in names or a in lst:
            continue
        lst.append(a)
        if len(r) > 1 and str(r[1]).strip():
            names[a] = str(r[1]).strip()
    return lst, names


def parse_labels(rows) -> dict[str, str]:
    out = {}
    for r in rows:
        if len(r) >= 2 and ADDR_RE.match(str(r[0]).strip().lower()) and str(r[1]).strip():
            out[str(r[0]).strip().lower()] = str(r[1]).strip()
    return out


def read_file_rows(name: str) -> list[list[str]]:
    p = os.path.join(HERE, name)
    if not os.path.exists(p):
        return []
    with open(p, encoding="utf-8") as f:
        return [r for r in csv.reader((ln.replace("\t", ",") for ln in f if ln.strip() and not ln.startswith("#")))]


# ─────────────────────────── 1) балансы ───────────────────────────
def balances_for(wallets: list[str]) -> dict[str, dict]:
    calls = []
    for w in wallets:
        calls.append(("eth_getBalance", [w, "latest"]))
        calls += [("eth_call", [{"to": t, "data": S_BALANCE_OF + pad(w)}, "latest"]) for t in (ADI, USDC, WETH)]
    res = rpc_batch(calls, strict=True)
    out = {}
    for i, w in enumerate(wallets):
        r = res[4 * i:4 * i + 4]
        b = [int(x, 16) if x and x != "0x" else 0 for x in r]
        out[w] = {"ETH": num(b[0], 18), "ADI": num(b[1], 18), "USDC": num(b[2], 6), "WETH": num(b[3], 18)}
    return out


def build_balances(wallets, names, bal):
    tot = {k: sum(bal[w][k] for w in wallets) for k in ("ADI", "USDC", "ETH", "WETH")}
    with_adi = sum(1 for w in wallets if bal[w]["ADI"] > 0)
    header = ["Кошелёк", "Имя", "ADI", "USDC", "ETH", "WETH", "% от ADI бандла"]
    rows = [[f"ИТОГО ({len(wallets)} кош., с ADI: {with_adi})", "", rnd(tot["ADI"], 2), rnd(tot["USDC"], 2),
             rnd(tot["ETH"]), rnd(tot["WETH"]), 100 if tot["ADI"] > 0 else 0]]
    for w in sorted(wallets, key=lambda x: -bal[x]["ADI"]):
        b = bal[w]
        rows.append([w, names.get(w, ""), rnd(b["ADI"], 2), rnd(b["USDC"], 2), rnd(b["ETH"]), rnd(b["WETH"]),
                     round(b["ADI"] / tot["ADI"] * 100, 4) if tot["ADI"] > 0 else 0])
    hist = [datetime.now(TZ).strftime("%Y-%m-%d %H:%M"), rnd(tot["ADI"], 2), rnd(tot["USDC"], 2), rnd(tot["ETH"]),
            rnd(tot["WETH"]), len(wallets), with_adi]
    return header, rows, hist, tot, with_adi


# ─────────────────────────── 2) история переводов (Alchemy) ───────────────────────────
def fetch_moves(wallets: list[str]) -> dict[str, dict[str, list[dict]]]:
    """{кошелёк: {hash: [движения ADI/USDC/WETH/ETH]}} — все входящие и исходящие, вся история."""
    base = {"fromBlock": "0x0", "toBlock": "latest", "category": ["external", "internal", "erc20"],
            "withMetadata": True, "excludeZeroValue": True, "maxCount": "0x3e8", "order": "asc"}
    qs = [(w, {**base, "fromAddress": w}) for w in wallets] + [(w, {**base, "toAddress": w}) for w in wallets]
    out: dict[str, dict[str, list[dict]]] = {w: {} for w in wallets}
    seen: set[str] = set()
    pages = 0
    while qs:
        res = rpc_batch([("alchemy_getAssetTransfers", [p]) for _, p in qs], strict=True, batch=1)
        nxt = []
        for (w, p), r in zip(qs, res):
            for t in r.get("transfers") or []:
                key = w + "|" + t["uniqueId"]
                if key in seen:
                    continue
                seen.add(key)
                m = move_from(t, w)
                if m:
                    out[w].setdefault(m["hash"], []).append(m)
            if r.get("pageKey"):
                nxt.append((w, {**p, "pageKey": r["pageKey"]}))
        pages += len(qs)
        qs = nxt
        if qs:
            log(f"  страниц истории: {pages}, ещё листаем {len(qs)}…")
    return out


def move_from(t: dict, w: str) -> dict | None:
    if t.get("category") in ("external", "internal"):
        token = ETH
    else:
        token = str((t.get("rawContract") or {}).get("address") or "").lower()
        if token not in TRACKED:
            return None                                   # другие токены и спам — не нужны
    frm, to = str(t.get("from") or "").lower(), str(t.get("to") or "").lower()
    if frm == to:
        return None
    raw_hex = (t.get("rawContract") or {}).get("value")
    d = TRACKED[token][1]
    raw = int(raw_hex, 16) if raw_hex and raw_hex != "0x" else int(round(float(t.get("value") or 0) * 10 ** 6)) * 10 ** (d - 6)
    if raw <= 0:
        return None
    direction = "in" if to == w else "out"
    ts = datetime.fromisoformat(t["metadata"]["blockTimestamp"].replace("Z", "+00:00"))
    return {"hash": t["hash"].lower(), "token": token, "raw": raw, "amount": num(raw, d), "dir": direction,
            "cp": frm if direction == "in" else to, "ts": int(ts.timestamp() * 1000)}


# ─────────────────────────── receipts (с кэшем) ───────────────────────────
def compact_receipt(rc: dict, ours: set[str]) -> dict:
    """Оставляем только нужные события: свопы, ордера CoW и переводы токенов с/на наши кошельки — кэш маленький."""
    logs = []
    for lg in rc.get("logs") or []:
        t = [x.lower() for x in lg.get("topics") or []]
        if not t or t[0] not in KEEP_TOPICS:
            continue
        if t[0] == T_TRANSFER and not (len(t) == 3 and (addr_t(t[1]) in ours or addr_t(t[2]) in ours)):
            continue
        if t[0] in (T_DEPOSIT, T_WITHDRAWAL) and not (len(t) == 2 and addr_t(t[1]) in ours):
            continue
        logs.append({"a": lg["address"].lower(), "t": t, "d": lg.get("data") or "0x", "i": int(lg["logIndex"], 16)})
    return {"from": (rc.get("from") or "").lower(), "to": (rc.get("to") or "").lower(),
            "status": rc.get("status"), "logs": logs}


SHARD_EVERY = 20000


def fetch_receipts(hashes: list[str], wallets: list[str]) -> dict[str, dict]:
    """Детали транзакций. Кэш — файлы-куски receipts_*.json.gz: новые дописываются отдельным куском,
    старые не переписываются (иначе на сотнях тысяч транзакций сохранение занимает часы)."""
    files = sorted(glob.glob(os.path.join(CACHE_DIR, "receipts*.json.gz")))
    cache: dict[str, dict] = {}
    for p in files:
        cache.update(load_json(os.path.basename(p), {}))
    if len(files) > 60:                                      # слишком много кусков — склеиваем в один
        save_json(f"receipts_{int(time.time() * 1000)}.json.gz", cache)
        for p in files:
            os.remove(p)
    need = [h for h in hashes if h not in cache]
    log(f"Транзакций: {len(hashes)}, уже в кэше: {len(hashes) - len(need)}, загружаем: {len(need)}")
    ours, buf, step, t0 = set(wallets), {}, 2000, time.time()
    for s in range(0, len(need), step):
        part = need[s:s + step]
        res = rpc_batch([("eth_getTransactionReceipt", [h]) for h in part], strict=True)
        for h, rc in zip(part, res):
            if rc:                                           # null = ещё не в блоке — не кэшируем
                cache[h] = buf[h] = compact_receipt(rc, ours)
        done = min(s + step, len(need))
        if len(buf) >= SHARD_EVERY or done == len(need):
            save_json(f"receipts_{int(time.time() * 1000)}.json.gz", buf)
            buf = {}
        if done % 20000 < step or done == len(need):
            el = time.time() - t0
            eta = el / done * (len(need) - done)
            log(f"  receipts: {done}/{len(need)} · прошло {el / 60:.0f} мин · осталось ~{eta / 60:.0f} мин")
    return cache


# ─────────────────────────── разбор транзакции ───────────────────────────
def wallet_deltas(rc: dict | None, w: str, moves: list[dict]) -> dict[str, int]:
    """Чистое изменение балансов кошелька в tx (raw). ETH и WETH — один актив «eth»."""
    d: dict[str, int] = {}

    def add(t, v):
        k = asset_key(t)
        d[k] = d.get(k, 0) + v

    for m in moves:                     # нативный ETH — из Alchemy (в логах его нет)
        if m["token"] == ETH:
            add(ETH, m["raw"] if m["dir"] == "in" else -m["raw"])
    if rc:
        for lg in rc["logs"]:
            t, wd = lg["t"], words(lg["d"])
            if t[0] == T_TRANSFER and len(t) == 3 and len(wd) == 1:          # ERC-20 (у NFT 4 топика)
                frm, to, v = addr_t(t[1]), addr_t(t[2]), int(wd[0], 16)
                if frm == w:
                    add(lg["a"], -v)
                if to == w:
                    add(lg["a"], v)
            elif lg["a"] == WETH and len(t) == 2 and wd and addr_t(t[1]) == w:
                if t[0] == T_DEPOSIT:
                    add(WETH, int(wd[0], 16))
                elif t[0] == T_WITHDRAWAL:
                    add(WETH, -int(wd[0], 16))
    else:
        for m in moves:
            if m["token"] != ETH:
                add(m["token"], m["raw"] if m["dir"] == "in" else -m["raw"])
    return {k: v for k, v in d.items() if v}


def swap_hops(logs: list[dict]) -> list[dict]:
    """Каждый Swap в tx: пул и сколько token0/token1 вошло в пул и вышло (raw)."""
    hops = []
    for lg in logs:
        t, wd, pool, idx = lg["t"], words(lg["d"]), lg["a"], lg["i"]
        if t[0] in (T_SWAP_V3, T_SWAP_PCS3) and len(wd) >= 2:
            a0, a1 = int256(wd[0]), int256(wd[1])                     # + = вошло в пул
            hops.append(dict(pool=pool, type="v3", idx=idx, in0=max(a0, 0), in1=max(a1, 0), out0=max(-a0, 0), out1=max(-a1, 0)))
        elif t[0] == T_SWAP_V2 and len(wd) >= 4:
            hops.append(dict(pool=pool, type="v2", idx=idx, in0=int(wd[0], 16), in1=int(wd[1], 16),
                             out0=int(wd[2], 16), out1=int(wd[3], 16)))
        elif t[0] == T_SWAP_V4 and len(t) >= 2 and len(wd) >= 6:
            a0, a1 = int256(wd[0]), int256(wd[1])                     # V4: − = отдали в пул, + = получили
            hops.append(dict(pool=t[1], type="v4", idx=idx, in0=max(-a0, 0), in1=max(-a1, 0), out0=max(a0, 0),
                             out1=max(a1, 0), event_fee=int(wd[5], 16)))
    return hops


def cow_trades(logs: list[dict]) -> list[dict]:
    out = []
    for lg in logs:
        t = lg["t"]
        if len(t) >= 2 and t[0] == T_COW_TRADE and lg["a"] == COW_SETTLEMENT:
            wd = words(lg["d"])
            if len(wd) >= 5:
                out.append(dict(owner=addr_t(t[1]), sell="0x" + wd[0][-40:], buy="0x" + wd[1][-40:], sell_amount=int(wd[2], 16)))
    return out


def cow_share(hops, trades, w, pools) -> list[tuple[dict, float]]:
    """CoW: только хопы в сторону нашего ордера и наша доля (наш sellAmount / все ордера пачки в ту же сторону)."""
    norm = lambda a: WETH if a in (COW_ETH, ETH, ZERO) else a  # noqa: E731
    out: dict[int, tuple[dict, float]] = {}
    for tr in (x for x in trades if x["owner"] == w):
        sell, buy = norm(tr["sell"]), norm(tr["buy"])
        same = sum(x["sell_amount"] for x in trades if norm(x["sell"]) == sell and norm(x["buy"]) == buy)
        share = tr["sell_amount"] / same if same else 0
        for h in hops:
            p = pools.get(h["pool"]) or {}
            if not p.get("token0") or not p.get("token1"):
                continue
            t0, t1 = norm(p["token0"]), norm(p["token1"])
            if sell not in (t0, t1) and buy not in (t0, t1):
                continue
            if (t0 if h["in0"] else t1) == buy:          # встречный поток — не наш
                continue
            prev = out.get(h["idx"])
            out[h["idx"]] = (h, min(1.0, share + (prev[1] if prev else 0)))
    return [x for x in out.values() if x[1] > 0]


# ─────────────────────────── пулы и токены (с кэшем) ───────────────────────────
POOLS: dict[str, dict] = {}


def load_pools(hops: list[dict]):
    POOLS.update(load_json("pools.json", {}))
    cl = {h["pool"]: h for h in hops if h["type"] != "v4" and h["pool"] not in POOLS}
    v4 = {h["pool"]: h for h in hops if h["type"] == "v4" and h["pool"] not in POOLS}
    if cl:
        addrs = list(cl)
        res = rpc_batch([("eth_call", [{"to": a, "data": s}, "latest"]) for a in addrs for s in (S_TOKEN0, S_TOKEN1, S_FEE, S_FACTORY)])
        for i, a in enumerate(addrs):
            t0, t1, fee, fac = res[4 * i:4 * i + 4]
            factory = addr_r(fac)
            if cl[a]["type"] == "v3":
                rate, dex = uint_r(fee), V3_FACTORIES.get(factory, "V3")
            else:
                dex, rate = V2_FACTORIES.get(factory, ("V2 (ставка 0.3% по умолчанию)", 3000))
            POOLS[a] = {"token0": addr_r(t0), "token1": addr_r(t1), "rate": rate, "dex": dex}
    if v4:
        ids = list(v4)
        res = rpc_batch([("eth_call", [{"to": V4_POSITION_MGR, "data": S_POOL_KEYS + i[2:52] + "0" * 14}, "latest"]) for i in ids])
        miss = []
        for pid, r in zip(ids, res):
            wd = words(r) if r and r != "0x" else []
            c0 = "0x" + wd[0][-40:] if len(wd) >= 5 else None
            c1 = "0x" + wd[1][-40:] if len(wd) >= 5 else None
            if not c1 or c1 == ZERO:
                miss.append(pid)
                continue
            POOLS[pid] = {"token0": ETH if c0 == ZERO else c0, "token1": c1, "rate": None, "dex": "Uniswap V4"}
        if miss:
            logs = rpc_batch([("eth_getLogs", [{"address": V4_POOL_MANAGER, "topics": [T_V4_INIT, pid],
                                                "fromBlock": "0x0", "toBlock": "latest"}]) for pid in miss])
            for pid, lg in zip(miss, logs):
                if lg:
                    c0, c1 = addr_t(lg[0]["topics"][2]), addr_t(lg[0]["topics"][3])
                    POOLS[pid] = {"token0": ETH if c0 == ZERO else c0, "token1": c1, "rate": None, "dex": "Uniswap V4"}
                else:
                    POOLS[pid] = {"dex": "Uniswap V4"}
    if cl or v4:
        save_json("pools.json", {k: v for k, v in POOLS.items() if v.get("token0")})


def load_tokens(addrs):
    TOK.update({k: v for k, v in load_json("tokens.json", {}).items() if k not in TOK})
    need = sorted({a for a in addrs if a and a != ETH and a not in TOK})
    if not need:
        return
    res = rpc_batch([("eth_call", [{"to": t, "data": s}, "latest"]) for t in need for s in (S_SYMBOL, S_DECIMALS)])
    for i, t in enumerate(need):
        d = uint_r(res[2 * i + 1])
        TOK[t] = {"sym": str_r(res[2 * i]) or short(t), "dec": 18 if d is None or d > 36 else d}
    save_json("tokens.json", {k: v for k, v in TOK.items() if k not in TRACKED})


# ─────────────────────────── 2) свопы и переводы ───────────────────────────
def new_sum() -> dict:
    keys = ("txs swaps adiBought usdcSpent ethSpent adiBoughtU adiSold usdcGot ethGot adiSoldU netAdi netUsdc netEth "
            "volUsdc volAdi feeAdi feeUsdc feeEth inAdi outAdi inUsdc outUsdc inEth outEth "
            "inIntAdi outIntAdi inIntUsdc outIntUsdc inIntEth outIntEth").split()
    return {k: 0 for k in keys}


def period() -> tuple[float, float]:
    def day(s):
        return datetime.strptime(s, "%Y-%m-%d").replace(tzinfo=TZ)
    lo = day(FROM_DATE).timestamp() * 1000 if FROM_DATE else float("-inf")
    hi = (day(TO_DATE) + timedelta(days=1)).timestamp() * 1000 if TO_DATE else float("inf")
    return lo, hi


def build_history(wallets: list[str], names: dict, labels: dict, moves: dict, receipts: dict, bal: dict) -> dict:
    ours = set(wallets)
    name_of = lambda a: names.get(a) or labels.get(a) or ""  # noqa: E731
    lo, hi = period()

    items = [{"w": w, "hash": h, "moves": ms, "ts": ms[0]["ts"]}
             for w in wallets for h, ms in moves[w].items() if lo <= ms[0]["ts"] < hi]
    items.sort(key=lambda it: (it["ts"], it["hash"], it["w"]))

    # проход 1: изменения балансов, хопы → какие пулы и токены нужны
    need_hops, need_tokens = {}, set()
    for it in items:
        rc = receipts.get(it["hash"])
        it["failed"] = bool(rc and rc.get("status") == "0x0")
        if it["failed"]:
            continue
        it["delta"] = wallet_deltas(rc, it["w"], it["moves"])
        it["hops"] = swap_hops(rc["logs"]) if rc else []
        it["trades"] = cow_trades(rc["logs"]) if rc else []
        vals = it["delta"].values()
        it["is_swap"] = bool(it["hops"]) and any(v > 0 for v in vals) and any(v < 0 for v in vals)
        if it["is_swap"]:
            for hp in it["hops"]:
                need_hops[hp["pool"]] = hp
            need_tokens |= set(it["delta"])
    load_pools(list(need_hops.values()))
    for p in POOLS.values():
        need_tokens |= {p.get("token0"), p.get("token1")}
    load_tokens(need_tokens)

    # проход 2: строки
    swap_rows, tr_rows = [], []
    S = {w: new_sum() for w in wallets}
    pool_agg: dict[str, dict] = {}
    cps: dict[str, dict] = {}
    daily: dict[str, dict] = {}

    for it in items:
        if it["failed"]:
            continue
        w, s = it["w"], S[it["w"]]
        s["txs"] += 1
        if it["is_swap"]:
            d = {t: num(v, dec(t)) for t, v in it["delta"].items()}
            adi, usdc, eth = d.get(ADI, 0), d.get(USDC, 0), d.get(ETH, 0)
            others = ", ".join(f"{sym(t)}: {'+' if v > 0 else '−'}{fmt(abs(v))}" for t, v in d.items() if t not in (ADI, USDC, ETH))

            rc = receipts[it["hash"]]
            note = ""
            if rc["from"] == w:
                use = [(h, 1.0) for h in it["hops"]]
            elif any(t["owner"] == w for t in it["trades"]):
                use = cow_share(it["hops"], it["trades"], w, POOLS)
                note = "CoW Swap: комиссии — наша доля пулов маршрута"
            else:
                use = [(h, 1.0) for h in it["hops"]]
                note = "tx отправил не этот кошелёк (агрегатор/релеер) — комиссии по всем пулам tx, проверь"

            fee: dict[str, float] = {}
            pool_txt = []
            for h, share in use:
                p = POOLS.get(h["pool"]) or {}
                if not p.get("token0") or not p.get("token1"):
                    pool_txt.append(short(h["pool"]) + " (?)")
                    continue
                rate = h["event_fee"] if h["type"] == "v4" else p.get("rate")
                zero_in = h["in0"] > 0
                tin = p["token0"] if zero_in else p["token1"]
                ain = num(h["in0"] if zero_in else h["in1"], dec(tin)) * share
                f = ain * rate / 1e6 if rate else 0
                k = asset_key(tin)
                fee[k] = fee.get(k, 0) + f
                pool_txt.append(f"{short(h['pool'])} {p.get('dex', '')} " + (f"{rate / 1e4:.2f}%" if rate is not None else "?"))
                g = pool_agg.setdefault(h["pool"], {"txs": set(), "in0": 0, "in1": 0, "fee0": 0, "fee1": 0, "rates": set()})
                g["txs"].add(it["hash"])
                if rate is not None:
                    g["rates"].add(rate)
                if zero_in:
                    g["in0"] += ain
                    g["fee0"] += f
                else:
                    g["in1"] += ain
                    g["fee1"] += f
            fee_other = ", ".join(f"{sym(t)}: {fmt(v)}" for t, v in fee.items() if t not in (ADI, USDC, ETH) and v > 0)

            action = "🟢 Купил ADI" if adi > 0 else "🔴 Продал ADI" if adi < 0 else "🔁 Своп"
            p_u = abs(usdc / adi) if adi and usdc and (adi > 0) != (usdc > 0) else ""
            p_e = abs(eth / adi) if adi and eth and (adi > 0) != (eth > 0) else ""
            swap_rows.append([ts_str(it["ts"]), w, name_of(w), action, rnd(adi), rnd(usdc), rnd(eth), others,
                              rnd(p_u, 8) if p_u != "" else "", rnd(p_e, 10) if p_e != "" else "", " | ".join(pool_txt),
                              rnd(fee.get(ADI, 0)), rnd(fee.get(USDC, 0)), rnd(fee.get(ETH, 0), 8), fee_other,
                              rc["to"], note, tx_link(it["hash"])])

            dd = daily.setdefault(ts_str(it["ts"])[:10], new_sum())
            for x in (s, dd):
                x["swaps"] += 1
                if adi > 0:
                    x["adiBought"] += adi
                    if usdc < 0:
                        x["usdcSpent"] += -usdc
                        x["adiBoughtU"] += adi
                    if eth < 0:
                        x["ethSpent"] += -eth
                elif adi < 0:
                    x["adiSold"] += -adi
                    if usdc > 0:
                        x["usdcGot"] += usdc
                        x["adiSoldU"] += -adi
                    if eth > 0:
                        x["ethGot"] += eth
                x["netAdi"] += adi
                x["netUsdc"] += usdc
                x["netEth"] += eth
                x["volUsdc"] += abs(usdc)
                x["volAdi"] += abs(adi)
                x["feeAdi"] += fee.get(ADI, 0)
                x["feeUsdc"] += fee.get(USDC, 0)
                x["feeEth"] += fee.get(ETH, 0)
        else:
            for m in it["moves"]:                  # переводы ADI / USDC / ETH / WETH
                internal = m["cp"] in ours
                sy = TRACKED[m["token"]][0]
                tr_rows.append([ts_str(m["ts"]), w, name_of(w), "⬇ пришло" if m["dir"] == "in" else "⬆ ушло", sy,
                                rnd(m["amount"]), m["cp"], name_of(m["cp"]), "да" if internal else "", tx_link(it["hash"])])
                col = "Adi" if sy == "ADI" else "Usdc" if sy == "USDC" else "Eth"
                if internal:
                    s[("inInt" if m["dir"] == "in" else "outInt") + col] += m["amount"]
                else:
                    s[("in" if m["dir"] == "in" else "out") + col] += m["amount"]
                c = cps.setdefault(m["cp"], {"outAdi": 0, "outUsdc": 0, "outEth": 0, "inAdi": 0, "inUsdc": 0, "inEth": 0,
                                             "n": 0, "first": m["ts"], "last": m["ts"], "wallets": set()})
                c[("out" if m["dir"] == "out" else "in") + col] += m["amount"]
                c["n"] += 1
                c["first"], c["last"] = min(c["first"], m["ts"]), max(c["last"], m["ts"])
                c["wallets"].add(w)

    ext = [a for a in cps if a not in ours]
    code = dict(zip(ext, rpc_batch([("eth_getCode", [a, "latest"]) for a in ext]))) if ext else {}

    tables = {}
    tables[SH_SWAPS] = (["Дата", "Кошелёк", "Имя", "Действие", "ADI (+получил / −отдал)", "USDC", "ETH (+WETH)", "Другие токены",
                         "Цена, USDC за 1 ADI", "Цена, ETH за 1 ADI", "Пулы (DEX, ставка)", "Комиссия в пулы, ADI",
                         "Комиссия, USDC", "Комиссия, ETH/WETH", "Комиссия, другие", "Через контракт", "Заметка", "Tx"], swap_rows)
    tables[SH_TRANSFERS] = (["Дата", "Кошелёк", "Имя", "Направление", "Токен", "Сумма", "Контрагент", "Имя / метка контрагента",
                             "Внутри бандла", "Tx"], tr_rows)

    def sum_row(label, nm, s, b):
        return [label, nm, s["txs"], s["swaps"], rnd(s["adiBought"], 2), rnd(s["usdcSpent"], 2), rnd(s["ethSpent"]),
                rnd(s["usdcSpent"] / s["adiBoughtU"], 8) if s["adiBoughtU"] else "", rnd(s["adiSold"], 2), rnd(s["usdcGot"], 2),
                rnd(s["ethGot"]), rnd(s["usdcGot"] / s["adiSoldU"], 8) if s["adiSoldU"] else "", rnd(s["netAdi"], 2),
                rnd(s["netUsdc"], 2), rnd(s["netEth"]), rnd(s["volUsdc"], 2), rnd(s["volAdi"], 2), rnd(s["feeAdi"]),
                rnd(s["feeUsdc"]), rnd(s["feeEth"], 8), rnd(s["inAdi"], 2), rnd(s["outAdi"], 2), rnd(s["inUsdc"], 2),
                rnd(s["outUsdc"], 2), rnd(s["inEth"]), rnd(s["outEth"]), rnd(s["inIntAdi"], 2), rnd(s["outIntAdi"], 2),
                rnd(b["ADI"], 2), rnd(b["USDC"], 2), rnd(b["ETH"]), rnd(b["WETH"])]

    T = new_sum()
    TB = {k: 0 for k in ("ADI", "USDC", "ETH", "WETH")}
    for w in wallets:
        for k in T:
            T[k] += S[w][k]
        for k in TB:
            TB[k] += bal[w][k]
    sum_rows = [sum_row(f"ИТОГО бандл ({len(wallets)} кош.)", "", T, TB)]
    for w in sorted(wallets, key=lambda x: (-S[x]["volUsdc"], -bal[x]["ADI"])):
        sum_rows.append(sum_row(w, name_of(w), S[w], bal[w]))
    tables[SH_SUMMARY] = (["Кошелёк", "Имя", "Транзакций", "Свопов", "Куплено ADI", "Потрачено USDC", "Потрачено ETH",
                           "Ср. цена покупки, USDC", "Продано ADI", "Получено USDC", "Получено ETH", "Ср. цена продажи, USDC",
                           "Нетто ADI (свопы)", "Нетто USDC (свопы)", "Нетто ETH (свопы)", "Объём, USDC", "Объём, ADI",
                           "Комиссия в пулы, ADI", "Комиссия в пулы, USDC", "Комиссия в пулы, ETH/WETH",
                           "Пришло ADI извне", "Ушло ADI наружу", "Пришло USDC извне", "Ушло USDC наружу",
                           "Пришло ETH/WETH извне", "Ушло ETH/WETH наружу", "Внутри бандла: пришло ADI",
                           "Внутри бандла: ушло ADI", "Баланс ADI", "Баланс USDC", "Баланс ETH", "Баланс WETH"], sum_rows)

    day_rows = []
    for day in sorted(daily):
        x = daily[day]
        day_rows.append([day, x["swaps"], rnd(x["adiBought"], 2), rnd(x["usdcSpent"], 2), rnd(x["ethSpent"]),
                         rnd(x["usdcSpent"] / x["adiBoughtU"], 8) if x["adiBoughtU"] else "", rnd(x["adiSold"], 2),
                         rnd(x["usdcGot"], 2), rnd(x["ethGot"]), rnd(x["usdcGot"] / x["adiSoldU"], 8) if x["adiSoldU"] else "",
                         rnd(x["netAdi"], 2), rnd(x["netUsdc"], 2), rnd(x["netEth"]), rnd(x["volUsdc"], 2), rnd(x["volAdi"], 2),
                         rnd(x["feeAdi"]), rnd(x["feeUsdc"]), rnd(x["feeEth"], 8)])
    tables[SH_DAILY] = (["День", "Свопов", "Куплено ADI", "Потрачено USDC", "Потрачено ETH", "Ср. цена покупки, USDC",
                         "Продано ADI", "Получено USDC", "Получено ETH", "Ср. цена продажи, USDC", "Нетто ADI", "Нетто USDC",
                         "Нетто ETH", "Объём, USDC", "Объём, ADI", "Комиссия в пулы, ADI", "Комиссия в пулы, USDC",
                         "Комиссия в пулы, ETH/WETH"], day_rows)

    pool_rows = []
    for a, g in pool_agg.items():
        p = POOLS.get(a) or {}
        s0, s1 = sym(p.get("token0") or ""), sym(p.get("token1") or "")
        link = (f'=HYPERLINK("https://app.uniswap.org/explore/pools/ethereum/{a}","{short(a)}")' if len(a) == 66
                else f'=HYPERLINK("https://etherscan.io/address/{a}","{short(a)}")')
        pool_rows.append([a, p.get("dex", ""), f"{s0}/{s1}", " / ".join(f"{r / 1e4:.2f}%" for r in sorted(g["rates"])),
                          len(g["txs"]), s0, rnd(g["in0"]), rnd(g["fee0"], 8), s1, rnd(g["in1"]), rnd(g["fee1"], 8), link])
    pool_rows.sort(key=lambda r: -r[4])
    tables[SH_POOLS] = (["Пул", "DEX", "Пара", "Ставка", "Свопов", "Токен A", "Вошло в пул, A", "Комиссия, A",
                         "Токен B", "Вошло в пул, B", "Комиссия, B", "Ссылка"], pool_rows)

    cp_rows = []
    for a, c in cps.items():
        typ = "наш (бандл)" if a in ours else ("контракт" if code.get(a) not in (None, "0x") else "кошелёк")
        cp_rows.append([a, name_of(a), typ, rnd(c["outAdi"], 2), rnd(c["outUsdc"], 2), rnd(c["outEth"]), rnd(c["inAdi"], 2),
                        rnd(c["inUsdc"], 2), rnd(c["inEth"]), c["n"], ts_str(c["first"]), ts_str(c["last"]), len(c["wallets"])])
    cp_rows.sort(key=lambda r: (r[2] == "наш (бандл)", -r[9]))
    tables[SH_CPARTIES] = (["Адрес", "Имя / метка", "Тип", "Ушло туда ADI", "Ушло туда USDC", "Ушло туда ETH/WETH",
                            "Пришло оттуда ADI", "Пришло оттуда USDC", "Пришло оттуда ETH/WETH", "Переводов", "Первый",
                            "Последний", "С кошельков бандла"], cp_rows)

    n_tx = len({it["hash"] for it in items})
    avg = lambda a, b: rnd(a / b, 8) if b else ""  # noqa: E731
    total = [
        ["Обновлено", datetime.now(TZ).strftime("%Y-%m-%d %H:%M") + f" ({TZ.key})"],
        ["Период", f"{FROM_DATE or 'вся история'} — {TO_DATE or 'сегодня'}"],
        ["Кошельков", len(wallets)],
        ["Транзакций", n_tx],
        ["Свопов", T["swaps"]],
        ["", ""],
        ["СВОПЫ", ""],
        ["Куплено ADI", rnd(T["adiBought"], 2)],
        ["  потрачено на это USDC", rnd(T["usdcSpent"], 2)],
        ["  потрачено на это ETH/WETH", rnd(T["ethSpent"])],
        ["  средняя цена покупки, USDC за ADI", avg(T["usdcSpent"], T["adiBoughtU"])],
        ["Продано ADI", rnd(T["adiSold"], 2)],
        ["  получено за это USDC", rnd(T["usdcGot"], 2)],
        ["  получено за это ETH/WETH", rnd(T["ethGot"])],
        ["  средняя цена продажи, USDC за ADI", avg(T["usdcGot"], T["adiSoldU"])],
        ["Нетто ADI (куплено − продано)", rnd(T["netAdi"], 2)],
        ["Нетто USDC (получено − потрачено)", rnd(T["netUsdc"], 2)],
        ["Нетто ETH/WETH", rnd(T["netEth"])],
        ["", ""],
        ["ОБЪЁМ ТОРГОВ", ""],
        ["Объём, USDC", rnd(T["volUsdc"], 2)],
        ["Объём, ADI", rnd(T["volAdi"], 2)],
        ["", ""],
        ["КОМИССИИ В ПУЛЫ (в том токене, в котором заплачены)", ""],
        ["Комиссия, ADI", rnd(T["feeAdi"])],
        ["Комиссия, USDC", rnd(T["feeUsdc"])],
        ["Комиссия, ETH/WETH", rnd(T["feeEth"], 8)],
        ["", ""],
        ["ПЕРЕВОДЫ (без переводов между кошельками бандла)", ""],
        ["Пришло ADI извне", rnd(T["inAdi"], 2)], ["Ушло ADI наружу", rnd(T["outAdi"], 2)],
        ["Пришло USDC извне", rnd(T["inUsdc"], 2)], ["Ушло USDC наружу", rnd(T["outUsdc"], 2)],
        ["Пришло ETH/WETH извне", rnd(T["inEth"])], ["Ушло ETH/WETH наружу", rnd(T["outEth"])],
        ["", ""],
        ["БАЛАНС СЕЙЧАС", ""],
        ["ADI", rnd(TB["ADI"], 2)], ["USDC", rnd(TB["USDC"], 2)], ["ETH", rnd(TB["ETH"])], ["WETH", rnd(TB["WETH"])],
        ["", ""],
        ["Подробно", "«по кошелькам», «свопы по дням», «пулы», «контрагенты». Все свопы и переводы построчно — "
                     "Excel: GitHub → Actions → запуск → внизу Artifacts"],
    ]
    tables = {SH_TOTAL: (["Показатель", "Значение"], total), **tables}

    failed = sum(1 for it in items if it["failed"])
    log(f"Свопов: {len(swap_rows)} · переводов: {len(tr_rows)}" + (f" · упавших tx пропущено: {failed}" if failed else ""))
    log(f"Куплено ADI: {fmt(T['adiBought'])} · продано: {fmt(T['adiSold'])} · объём USDC: {fmt(T['volUsdc'])}")
    log(f"Комиссии в пулы: {fmt(T['feeUsdc'])} USDC · {fmt(T['feeAdi'])} ADI · {T['feeEth']:.6f} ETH")
    return tables


# ─────────────────────────── вывод: Google Sheets ───────────────────────────
class Sheets:
    def __init__(self):
        import gspread
        from google.oauth2.service_account import Credentials
        try:
            info = json.loads(GOOGLE_CREDENTIALS)
        except json.JSONDecodeError:
            sys.exit("GOOGLE_CREDENTIALS — это не JSON. Вставь в секрет весь файл ключа сервисного аккаунта целиком.")
        creds = Credentials.from_service_account_info(info, scopes=["https://www.googleapis.com/auth/spreadsheets"])
        self.gspread = gspread
        self.email = info.get("client_email", "")
        try:
            self.ss = gspread.authorize(creds).open_by_key(SPREADSHEET_ID)
        except gspread.exceptions.APIError as e:
            sys.exit(f"Нет доступа к таблице: {e}.\nОткрой таблицу → «Настройки доступа» → добавь {self.email} как Редактора.")
        except gspread.exceptions.SpreadsheetNotFound:
            sys.exit(f"Таблица не найдена. Проверь SPREADSHEET_ID и что она открыта для {self.email} (Редактор).")

    def ws(self, name, rows=100, cols=26):
        try:
            return self.ss.worksheet(name)
        except self.gspread.WorksheetNotFound:
            return self.ss.add_worksheet(title=name, rows=rows, cols=cols)

    def read(self, name) -> list[list[str]]:
        try:
            return self.ss.worksheet(name).get_all_values()[1:]
        except self.gspread.WorksheetNotFound:
            return []

    def ensure_wallets_sheet(self):
        ws = self.ws(SH_WALLETS, rows=500, cols=2)
        if not ws.get_all_values():
            ws.update(values=[["Адрес кошелька", "Имя (необязательно)"]], range_name="A1")
            ws.format("1:1", {"textFormat": {"bold": True}})
            ws.freeze(rows=1)

    def write(self, name, header, rows, highlight_first=False):
        data = [header] + [[("" if v is None else v) for v in r] for r in rows]
        ws = self.ws(name, rows=len(data) + 10, cols=len(header))
        ws.clear()
        ws.resize(rows=max(len(data), 2), cols=len(header))
        for i in range(0, len(data), 5000):
            ws.update(values=data[i:i + 5000], range_name=f"A{i + 1}", value_input_option="USER_ENTERED")
        ws.format("1:1", {"textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
                          "backgroundColor": {"red": 0.26, "green": 0.52, "blue": 0.96}, "wrapStrategy": "WRAP"})
        if highlight_first and len(data) > 1:
            ws.format("2:2", {"textFormat": {"bold": True}, "backgroundColor": {"red": 1, "green": 0.95, "blue": 0.8}})
        ws.freeze(rows=1)

    def append(self, name, header, row):
        ws = self.ws(name, rows=1000, cols=len(header))
        if not ws.get_all_values():
            ws.update(values=[header], range_name="A1")
            ws.format("1:1", {"textFormat": {"bold": True}})
            ws.freeze(rows=1)
        ws.append_row(row, value_input_option="USER_ENTERED")


# ─────────────────────────── вывод: Excel ───────────────────────────
XL_MAX_ROWS = 1_000_000          # в листе Excel максимум 1 048 576 строк — больше делим на «свопы 2», «свопы 3»…


def write_excel(path, tables: dict):
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Font, PatternFill
    wb = Workbook(write_only=True)            # пишется потоком — не держит весь файл в памяти
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="4285F4")
    hl_font, hl_fill = Font(bold=True), PatternFill("solid", fgColor="FFF2CC")

    def styled(ws, vals, font, fill):
        out = []
        for v in vals:
            c = WriteOnlyCell(ws, value=v)
            c.font, c.fill = font, fill
            out.append(c)
        return out

    for name, (header, rows, hl) in tables.items():
        for k, s in enumerate(range(0, max(len(rows), 1), XL_MAX_ROWS)):
            ws = wb.create_sheet((name if k == 0 else f"{name} {k + 1}")[:31])
            ws.freeze_panes = "A2"
            ws.append(styled(ws, header, head_font, head_fill))
            for j, r in enumerate(rows[s:s + XL_MAX_ROWS]):
                r = ["" if v is None else v for v in r]
                ws.append(styled(ws, r, hl_font, hl_fill) if hl and s == 0 and j == 0 else r)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)
    log(f"Excel: {path} ({os.path.getsize(path) / 1e6:.1f} МБ)")


# ─────────────────────────── запуск ───────────────────────────
def main(mode: str):
    if not ALCHEMY_URL or "<" in ALCHEMY_URL:
        sys.exit("Не задан ALCHEMY_URL (секрет в GitHub: Settings → Secrets and variables → Actions).")
    t0 = time.time()
    sheets = Sheets() if (SPREADSHEET_ID and GOOGLE_CREDENTIALS) else None
    if sheets:
        log(f"Google Таблица подключена (сервисный аккаунт {sheets.email})")
        sheets.ensure_wallets_sheet()
        wallets, names = parse_wallets(sheets.read(SH_WALLETS))
        labels = parse_labels(sheets.read(SH_LABELS))
    else:
        log("Google Таблица не подключена — кошельки из wallets.txt, результат только в Excel")
        wallets, names = parse_wallets(read_file_rows("wallets.txt"))
        labels = parse_labels(read_file_rows("labels.csv"))
    if not wallets:
        sys.exit("Нет кошельков: вставь адреса в лист «кошельки» (столбец A, со 2-й строки) или в wallets.txt.")
    log(f"Кошельков: {len(wallets)}, меток: {len(labels)}")

    tables: dict[str, tuple] = {}
    bal = balances_for(wallets)
    if mode in ("balances", "all"):
        header, rows, hist, tot, with_adi = build_balances(wallets, names, bal)
        tables[SH_BALANCES] = (header, rows, True)
        log(f"ADI на бандле: {fmt(tot['ADI'])} · USDC: {fmt(tot['USDC'])} · ETH: {tot['ETH']:.4f} · WETH: {tot['WETH']:.4f}"
            f" · кошельков с ADI: {with_adi}")
        if sheets:
            sheets.append(SH_BAL_HIST, ["Дата", "ADI", "USDC", "ETH", "WETH", "Кошельков", "С ADI > 0"], hist)
    if mode in ("history", "all"):
        if FROM_DATE or TO_DATE:
            log(f"Период: {FROM_DATE or 'начало'} — {TO_DATE or 'сегодня'}")
        log("Загружаю историю переводов…")
        moves = fetch_moves(wallets)
        lo, hi = period()
        hashes = sorted({h for w in wallets for h, ms in moves[w].items() if lo <= ms[0]["ts"] < hi})
        per_wallet = sorted(((sum(1 for ms in moves[w].values() if lo <= ms[0]["ts"] < hi), w) for w in wallets), reverse=True)
        log("Больше всего транзакций: " + ", ".join(f"{names.get(w) or short(w)} — {n}" for n, w in per_wallet[:5]))
        receipts = fetch_receipts(hashes, wallets)
        hist_tables = build_history(wallets, names, labels, moves, receipts, bal)
        del receipts, moves
        for name, (h, r) in hist_tables.items():
            tables[name] = (h, r, name == SH_SUMMARY)

    if sheets:
        for name, (h, r, hl) in tables.items():
            if name in EXCEL_ONLY:
                continue                       # построчные списки — только в Excel
            log(f"Пишу лист «{name}»: {len(r)} строк")
            sheets.write(name, h, r, hl)
    stamp = datetime.now(TZ).strftime("%Y-%m-%d_%H-%M")
    write_excel(os.path.join(OUT_DIR, f"adi_bundle_{mode}_{stamp}.xlsx"), tables)
    log(f"Готово за {time.time() - t0:.0f} с")


if __name__ == "__main__":
    m = (sys.argv[1] if len(sys.argv) > 1 else "all").lower()
    if m not in ("balances", "history", "all"):
        sys.exit("Режим: balances | history | all")
    main(m)
