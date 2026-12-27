#!/usr/bin/env python3
"""
WinGo 1,000-Draw Collector & Statistical Audit Generator
Standard library only (Python 3.10+).

Outputs:
  - wingo_<mode>_history.jsonl  (resumable raw cache)
  - wingo_<mode>_1000.csv       (clean CSV for upload/Excel)
  - wingo_<mode>_report.txt     (full audit report to upload/paste for review)

Examples:
  python wingo_1000.py --mode 1m --target 1000
  python wingo_1000.py --mode 30s --target 1000
  python wingo_1000.py --mode 1m --once            # Single fetch + update report (for GitHub Actions)
  python wingo_1000.py --mode 1m --report-only     # Generate report from currently cached draws
"""

import argparse
import csv
import json
import math
import os
import time
import urllib.error
import urllib.request
from collections import Counter
from datetime import datetime, timezone

ENDPOINTS = {
    "1m": {
        "url": "https://draw.ar-lottery01.com/WinGo/WinGo_1M/GetHistoryIssuePage.json",
        "default_interval": 480,  # 8 min (10-row buffer covers 10 min)
        "daily_max": "1440",
    },
    "30s": {
        "url": "https://draw.ar-lottery01.com/WinGo/WinGo_30S/GetHistoryIssuePage.json",
        "default_interval": 240,  # 4 min (10-row buffer covers 5 min)
        "daily_max": "2880",
    },
}


# ---------------------------------------------------------------------------
# Pure-Python Statistical Math
# ---------------------------------------------------------------------------

def norm_p(z: float) -> float:
    return math.erfc(abs(z) / math.sqrt(2.0))


def chi2_sf(x: float, df: int) -> float:
    if x <= 0.0:
        return 1.0
    if df <= 0:
        return 1.0
    if df == 1:
        return math.erfc(math.sqrt(x / 2.0))

    a = df / 2.0
    z = x / 2.0
    log_pre = -z + a * math.log(z) - math.lgamma(a)

    if z < a + 1.0:
        ap = a
        term = 1.0 / a
        total = term
        for _ in range(300):
            ap += 1.0
            term *= z / ap
            total += term
            if abs(term) < abs(total) * 1e-13:
                break
        return max(0.0, min(1.0, 1.0 - total * math.exp(log_pre)))
    else:
        tiny = 1e-30
        b = z + 1.0 - a
        c = 1.0 / tiny
        d = 1.0 / b
        h = d
        for i in range(1, 300):
            an = -i * (i - a)
            b += 2.0
            d = an * d + b
            if abs(d) < tiny:
                d = tiny
            c = b + an / c
            if abs(c) < tiny:
                c = tiny
            d = 1.0 / d
            delta = d * c
            h *= delta
            if abs(delta - 1.0) < 1e-13:
                break
        return max(0.0, min(1.0, math.exp(log_pre) * h))


def flag(p: float) -> str:
    if p < 0.01:
        return "SIGNIFICANT (p < 0.01) !!"
    if p < 0.05:
        return "BORDERLINE  (p < 0.05) !"
    return "PASS (random)"


# ---------------------------------------------------------------------------
# Fetching & Storage
# ---------------------------------------------------------------------------

def fetch_json(url: str, timeout: int = 12) -> list[dict]:
    sep = "&" if "?" in url else "?"
    full_url = f"{url}{sep}ts={int(time.time() * 1000)}"
    req = urllib.request.Request(
        full_url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/131.0.0.0 Safari/537.36"
            ),
            "Accept": "application/json, text/plain, */*",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        payload = json.loads(resp.read().decode("utf-8"))

    rows = []
    for item in payload.get("data", {}).get("list", []):
        issue = str(item.get("issueNumber") or item.get("period") or "").strip()
        try:
            num = int(item.get("number"))
        except (TypeError, ValueError):
            continue
        if issue and 0 <= num <= 9:
            rows.append({"issue": issue, "number": num})
    return rows


def probe_pagination(base_url: str) -> str:
    """Checks once whether the endpoint supports historical pageSize/pageNo."""
    try:
        base = fetch_json(base_url)
        paged = fetch_json(f"{base_url}?pageNo=2&pageSize=100")
        base_ids = {r["issue"] for r in base}
        paged_ids = {r["issue"] for r in paged}
        if len(paged) > len(base) or (paged_ids and paged_ids != base_ids):
            return f"Pagination supported ({len(paged)} rows returned)"
        return f"Rolling {len(base)}-row snapshot only (pagination ignored by server)"
    except Exception as exc:
        return f"Probe skipped ({exc})"


def load_cache(path: str) -> dict[str, int]:
    data: dict[str, int] = {}
    if not os.path.exists(path):
        return data
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                obj = json.loads(line)
                data[str(obj["issue"])] = int(obj["number"])
            except (KeyError, ValueError, json.JSONDecodeError):
                continue
    return data


def save_cache(path: str, records: dict[str, int]) -> None:
    with open(path, "w", encoding="utf-8") as f:
        for issue in sorted(records.keys()):
            f.write(json.dumps({"issue": issue, "number": records[issue]}) + "\n")


def export_csv(path: str, draws: list[tuple[str, int]]) -> None:
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["issue", "number", "side"])
        for issue, num in draws:
            w.writerow([issue, num, "BIG" if num >= 5 else "SMALL"])


# ---------------------------------------------------------------------------
# Continuity & Eagle Fly Logic
# ---------------------------------------------------------------------------

def is_consecutive(prev_issue: str, curr_issue: str, daily_max: str) -> bool:
    try:
        if int(curr_issue) - int(prev_issue) == 1:
            return True
    except ValueError:
        pass
    # Midnight UTC rollover (e.g., ...1440 -> next day ...0001)
    if prev_issue.endswith(daily_max) and curr_issue.endswith("0001"):
        return True
    return False


def split_contiguous_segments(draws: list[tuple[str, int]], daily_max: str) -> list[list[tuple[str, int]]]:
    if not draws:
        return []
    segments = [[draws[0]]]
    for i in range(1, len(draws)):
        if is_consecutive(draws[i - 1][0], draws[i][0], daily_max):
            segments[-1].append(draws[i])
        else:
            segments.append([draws[i]])
    return segments


def eagle_predict(history: list[str]) -> tuple[str, str]:
    opp = lambda s: "S" if s == "B" else "B"
    last = history[-1]

    streak = 0
    for s in reversed(history):
        if s == last:
            streak += 1
        else:
            break

    abab = 1
    for i in range(len(history) - 1, 0, -1):
        if history[i] != history[i - 1]:
            abab += 1
        else:
            break

    groups = []
    for s in history:
        if groups and groups[-1][0] == s:
            groups[-1][1] += 1
        else:
            groups.append([s, 1])
    aabb = 0
    if len(groups) >= 2 and groups[-1][1] <= 2:
        total = groups[-1][1]
        for i in range(len(groups) - 2, -1, -1):
            if groups[i][1] == 2:
                total += 2
            else:
                break
        if total - groups[-1][1] >= 2:
            aabb = total

    if aabb >= 4:
        return (opp(last) if streak == 2 else last), "AABB"
    if len(history) >= 3 and aabb < 4 and abab < 3:
        tail = "".join(history[-3:])
        if tail == "SBB":
            return "B", "SBB"
        if tail == "BSS":
            return "S", "BSS"

    recent = history[-10:]
    weighted = sum((1 if s == "B" else -1) * (i + 1) for i, s in enumerate(recent))
    if weighted == 0:
        return opp(last), "TREND"
    return ("B" if weighted > 0 else "S"), "TREND"


# ---------------------------------------------------------------------------
# Report Generation
# ---------------------------------------------------------------------------

def build_report(draws: list[tuple[str, int]], mode: str, daily_max: str) -> str:
    lines: list[str] = []
    add = lines.append
    n = len(draws)
    now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")

    add("=" * 74)
    add(f" WINGO {mode.upper()} STATISTICAL AUDIT REPORT  |  Generated: {now_utc}")
    add("=" * 74)

    if n < 20:
        add(f"Not enough draws yet ({n} collected). Need at least 20 (target: 1000).")
        return "\n".join(lines) + "\n"

    issues = [d[0] for d in draws]
    nums = [d[1] for d in draws]
    sides = ["B" if x >= 5 else "S" for x in nums]

    segments = split_contiguous_segments(draws, daily_max)
    gaps = len(segments) - 1
    longest_seg = max(len(s) for s in segments)
    contiguous_pairs = sum(max(0, len(s) - 1) for s in segments)

    add(f" Sample Size         : {n} unique draws")
    add(f" Issue Range         : {issues[0]}  ->  {issues[-1]}")
    add(f" Contiguous Segments : {len(segments)} ({gaps} gap(s) | longest unbroken run: {longest_seg})")
    add(f" Contiguous Pairs    : {contiguous_pairs} / {n - 1} ({contiguous_pairs / (n - 1):.1%})")
    if n < 500:
        add(" [!] Note: Sample is below 500; keep collecting to 1,000 for high confidence.")

    # 1. Chi-Square Uniformity
    counts = Counter(nums)
    exp_d = n / 10.0
    chi2_d = sum(((counts[d] - exp_d) ** 2) / exp_d for d in range(10))
    p_d = chi2_sf(chi2_d, 9)
    big = sides.count("B")
    small = n - big
    chi2_bs = ((big - small) ** 2) / n
    p_bs = chi2_sf(chi2_bs, 1)

    add("\n--- 1. CHI-SQUARE UNIFORMITY (DIGITS 0-9 & BIG/SMALL) ---")
    add(" Digit Counts : " + "  ".join(f"{d}:{counts[d]}" for d in range(10)))
    add(f" Digits (df=9): chi2 = {chi2_d:7.3f} | p = {p_d:.4f} | {flag(p_d)}")
    add(f" BIG vs SMALL : BIG={big} ({big/n:.2%}), SMALL={small} ({small/n:.2%}) | chi2 = {chi2_bs:6.3f} | p = {p_bs:.4f} | {flag(p_bs)}")

    # 2. Runs Test (on longest unbroken segment if gaps exist, else full sequence)
    seg_sides = ["B" if x >= 5 else "S" for _, x in max(segments, key=len)]
    sn = len(seg_sides)
    nb, ns = seg_sides.count("B"), seg_sides.count("S")
    runs = 1 + sum(1 for i in range(1, sn) if seg_sides[i] != seg_sides[i - 1])
    mu = (2.0 * nb * ns) / sn + 1.0 if sn > 1 else 1.0
    var = (2.0 * nb * ns * (2.0 * nb * ns - sn)) / ((sn ** 2) * (sn - 1)) if sn > 1 else 0.0
    z_run = (runs - mu) / math.sqrt(var) if var > 0 else 0.0
    p_run = norm_p(z_run)

    add(f"\n--- 2. WALD-WOLFOWITZ RUNS TEST (LONGEST UNBROKEN BLOCK: N={sn}) ---")
    add(f" Observed Runs : {runs}  (Expected: {mu:.1f})")
    add(f" Z-Score       : {z_run:+.3f} | p = {p_run:.4f} | {flag(p_run)}")

    # Streak-Length Distribution across all contiguous segments
    streak_hist: Counter[int] = Counter()
    for seg in segments:
        s_list = ["B" if x >= 5 else "S" for _, x in seg]
        cur = 1
        for i in range(1, len(s_list)):
            if s_list[i] == s_list[i - 1]:
                cur += 1
            else:
                streak_hist[min(cur, 7)] += 1
                cur = 1
        streak_hist[min(cur, 7)] += 1
    tot_runs = sum(streak_hist.values()) or 1
    add(" Streak Lengths (Observed vs Fair Geometric Expectation):")
    for k in range(1, 7):
        exp_k = tot_runs * (0.5 ** k)
        add(f"   Len {k}  : {streak_hist[k]:4d}  (expected ~{exp_k:5.1f})")
    add(f"   Len 7+ : {streak_hist[7]:4d}  (expected ~{tot_runs * (0.5 ** 6):5.1f})")

    # 3. Autocorrelation (on contiguous lag pairs across all segments)
    y_all = [1.0 if s == "B" else -1.0 for s in sides]
    mean_y = sum(y_all) / n
    var_y = sum((v - mean_y) ** 2 for v in y_all) / n
    max_lag = min(10, max(1, longest_seg // 4))
    lb_q = 0.0

    add("\n--- 3. AUTOCORRELATION (CONTIGUOUS LAGS 1-10) & LJUNG-BOX ---")
    add(" Lag | Pairs |   Corr (r) |  Z-Score |  p-value | Flag")
    for k in range(1, max_lag + 1):
        prod_sum = 0.0
        pairs_k = 0
        for seg in segments:
            ys = [1.0 if x >= 5 else -1.0 for _, x in seg]
            for t in range(k, len(ys)):
                prod_sum += (ys[t] - mean_y) * (ys[t - k] - mean_y)
                pairs_k += 1
        rk = (prod_sum / (pairs_k * var_y)) if (pairs_k > 0 and var_y > 0) else 0.0
        zk = rk * math.sqrt(pairs_k) if pairs_k > 0 else 0.0
        pk = norm_p(zk)
        lb_q += (rk ** 2) / max(1, n - k)
        add(f"  {k:2d} | {pairs_k:5d} | {rk:+10.4f} | {zk:+8.3f} |   {pk:.4f} | {'*' if pk < 0.05 else ''}")
    lb_q *= n * (n + 2)
    lb_p = chi2_sf(lb_q, max_lag)
    add(f" Ljung-Box Joint Q(df={max_lag}) = {lb_q:.3f} | p = {lb_p:.4f} | {flag(lb_p)}")

    # 4. Markov Order-1 & Order-2 (strictly contiguous transitions only)
    m1 = {"B": {"B": 0, "S": 0}, "S": {"B": 0, "S": 0}}
    m2 = {st: {"B": 0, "S": 0} for st in ("BB", "BS", "SB", "SS")}
    for seg in segments:
        ss = ["B" if x >= 5 else "S" for _, x in seg]
        for a, b in zip(ss, ss[1:]):
            m1[a][b] += 1
        for i in range(2, len(ss)):
            m2[ss[i - 2] + ss[i - 1]][ss[i]] += 1

    a, b, c, d = m1["B"]["B"], m1["B"]["S"], m1["S"]["B"], m1["S"]["S"]
    tot1 = a + b + c + d
    denom1 = (a + b) * (c + d) * (a + c) * (b + d)
    chi2_indep = (tot1 * ((a * d - b * c) ** 2) / denom1) if denom1 > 0 else 0.0
    p_indep = chi2_sf(chi2_indep, 1)

    chi2_m1 = sum(((m1[s]["B"] - m1[s]["S"]) ** 2) / (m1[s]["B"] + m1[s]["S"]) for s in ("B", "S") if (m1[s]["B"] + m1[s]["S"]) > 0)
    p_m1 = chi2_sf(chi2_m1, 2)

    chi2_m2 = 0.0
    df2 = 0
    for st in ("BB", "BS", "SB", "SS"):
        rn = m2[st]["B"] + m2[st]["S"]
        if rn > 0:
            chi2_m2 += ((m2[st]["B"] - m2[st]["S"]) ** 2) / rn
            df2 += 1
    p_m2 = chi2_sf(chi2_m2, df2) if df2 else 1.0

    add("\n--- 4. MARKOV TRANSITION TESTS (STRICTLY CONTIGUOUS PAIRS) ---")
    for st in ("B", "S"):
        rt = m1[st]["B"] + m1[st]["S"] or 1
        add(f" Order-1  {st} -> BIG: {m1[st]['B']:4d} ({m1[st]['B']/rt:5.1%}) | SMALL: {m1[st]['S']:4d} ({m1[st]['S']/rt:5.1%})")
    add(f"   Independence (df=1) : chi2 = {chi2_indep:6.3f} | p = {p_indep:.4f} | {flag(p_indep)}")
    add(f"   vs Fair 50/50 (df=2): chi2 = {chi2_m1:6.3f} | p = {p_m1:.4f} | {flag(p_m1)}")
    add(" Order-2 Transitions:")
    for st in ("BB", "BS", "SB", "SS"):
        rt = m2[st]["B"] + m2[st]["S"] or 1
        add(f"   {st} -> BIG: {m2[st]['B']:4d} ({m2[st]['B']/rt:5.1%}) | SMALL: {m2[st]['S']:4d} ({m2[st]['S']/rt:5.1%})")
    add(f"   vs Fair 50/50 (df={df2}): chi2 = {chi2_m2:6.3f} | p = {p_m2:.4f} | {flag(p_m2)}")

    # 5. Split-Half Validation (First 50% vs Second 50%)
    mid = n // 2
    h1_segs = split_contiguous_segments(draws[:mid], daily_max)
    h2_segs = split_contiguous_segments(draws[mid:], daily_max)

    def calc_m2(seg_list):
        tbl = {st: {"B": 0, "S": 0} for st in ("BB", "BS", "SB", "SS")}
        for seg in seg_list:
            ss = ["B" if x >= 5 else "S" for _, x in seg]
            for i in range(2, len(ss)):
                tbl[ss[i - 2] + ss[i - 1]][ss[i]] += 1
        return tbl

    t1, t2 = calc_m2(h1_segs), calc_m2(h2_segs)
    add(f"\n--- 5. SPLIT-HALF OUT-OF-SAMPLE CHECK (HALF 1: {mid} vs HALF 2: {n - mid}) ---")
    best_st, best_side, best_rate = None, None, 0.0
    for st in ("BB", "BS", "SB", "SS"):
        r1 = t1[st]["B"] + t1[st]["S"]
        r2 = t2[st]["B"] + t2[st]["S"]
        p1b = t1[st]["B"] / r1 if r1 else 0.5
        p2b = t2[st]["B"] / r2 if r2 else 0.5
        add(f"   {st} -> BIG : Half 1 = {p1b:5.1%} (n={r1:3d})  |  Half 2 = {p2b:5.1%} (n={r2:3d})")
        pick_side = "B" if p1b >= 0.5 else "S"
        pick_rate = max(p1b, 1.0 - p1b)
        if r1 >= 10 and pick_rate > best_rate:
            best_st, best_side, best_rate = st, pick_side, pick_rate
    if best_st:
        h2_tot = t2[best_st]["B"] + t2[best_st]["S"]
        h2_hit = t2[best_st][best_side]
        h2_wr = (h2_hit / h2_tot) if h2_tot else 0.0
        add(f"   Strongest Half-1 pattern ({best_st} -> {best_side} @ {best_rate:.1%}) tested on Half 2: {h2_hit}/{h2_tot} ({h2_wr:.1%})")

    # 6. Honest Eagle Fly Backtest (strictly inside unbroken segments >= 11)
    stats = {r: [0, 0] for r in ("AABB", "SBB", "BSS", "TREND")}
    for seg in segments:
        ss = ["B" if x >= 5 else "S" for _, x in seg]
        for i in range(10, len(ss)):
            pred, rule = eagle_predict(ss[:i])
            stats[rule][1] += 1
            if pred == ss[i]:
                stats[rule][0] += 1
    tot_b = sum(v[1] for v in stats.values())
    tot_w = sum(v[0] for v in stats.values())
    wr = (tot_w / tot_b) if tot_b else 0.0
    z_ef = (tot_w - 0.5 * tot_b) / (0.5 * math.sqrt(tot_b)) if tot_b else 0.0
    p_ef = norm_p(z_ef) if tot_b else 1.0
    pnl = tot_w * 96 - (tot_b - tot_w) * 100

    add("\n--- 6. HONEST EAGLE FLY BACKTEST (NO OPPOSITE-NUMBER INFLATION) ---")
    for r_name, (w, t) in stats.items():
        add(f"   {r_name:<6} : {w:4d} / {t:<4d} ({(w/t if t else 0.0):5.1%})")
    add(f"   TOTAL  : {tot_w} / {tot_b} ({wr:.2%}) | Z = {z_ef:+.3f} | p = {p_ef:.4f}")
    add(f"   Flat Rs 100 Net P&L (2% fee) : Rs {pnl:+,d}  (Breakeven > 51.02%)")

    # Summary Verdict
    checks = [
        ("Digit Uniformity", p_d),
        ("Big/Small Balance", p_bs),
        ("Runs Test", p_run),
        ("Ljung-Box Autocorrelation", lb_p),
        ("Markov Order-1", p_m1),
        ("Markov Order-2", p_m2),
    ]
    sig = [name for name, pv in checks if pv < 0.01]
    bord = [name for name, pv in checks if 0.01 <= pv < 0.05]
    add("\n--- SUMMARY ---")
    if sig:
        add(" [!] Strong deviation (p < 0.01) in: " + ", ".join(sig))
    elif bord:
        add(" [~] Borderline (0.01 <= p < 0.05) in: " + ", ".join(bord))
    else:
        add(" [OK] All 6 statistical tests are consistent with a fair independent 0-9 draw.")
    add("=" * 74)
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------------------
# Main CLI
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(description="Collect 1,000 WinGo draws and generate audit report.")
    parser.add_argument("--mode", choices=["1m", "30s"], default="1m", help="WinGo feed: 1m or 30s (default: 1m)")
    parser.add_argument("--target", type=int, default=1000, help="Stop once N unique draws are saved (default: 1000)")
    parser.add_argument("--interval", type=int, default=0, help="Seconds between polls (0 = optimal default)")
    parser.add_argument("--once", action="store_true", help="Fetch once, update files/report, and exit (for cron/GitHub Actions)")
    parser.add_argument("--report-only", action="store_true", help="Skip fetching; regenerate report & CSV from cache")
    parser.add_argument("--outdir", default=".", help="Folder to store cache, CSV, and report")
    args = parser.parse_args()

    cfg = ENDPOINTS[args.mode]
    interval = args.interval or cfg["default_interval"]
    os.makedirs(args.outdir, exist_ok=True)

    cache_path = os.path.join(args.outdir, f"wingo_{args.mode}_history.jsonl")
    csv_path = os.path.join(args.outdir, f"wingo_{args.mode}_1000.csv")
    report_path = os.path.join(args.outdir, f"wingo_{args.mode}_report.txt")

    records = load_cache(cache_path)
    print(f"[INFO] Mode: WinGo {args.mode.upper()} | Cached draws: {len(records)} / {args.target}")

    if not args.report_only:
        if not args.once:
            print(f"[PROBE] {probe_pagination(cfg['url'])}")

        while True:
            try:
                batch = fetch_json(cfg["url"])
                before = len(records)
                for row in batch:
                    records[row["issue"]] = row["number"]
                added = len(records) - before
                if added > 0:
                    save_cache(cache_path, records)
                ts = datetime.now().strftime("%H:%M:%S")
                pct = min(100.0, 100.0 * len(records) / max(1, args.target))
                print(f"[{ts}] +{added} new | Total: {len(records)} / {args.target} ({pct:.1f}%)")
            except (urllib.error.URLError, TimeoutError, json.JSONDecodeError) as exc:
                print(f"[WARN] Fetch failed: {exc}")

            if args.once or len(records) >= args.target:
                break

            try:
                time.sleep(interval)
            except KeyboardInterrupt:
                print("\n[INFO] Stopped early by user. Generating report with collected draws...")
                break

    draws = sorted(records.items(), key=lambda kv: kv[0])
    if draws:
        export_csv(csv_path, draws)
    report_text = build_report(draws, args.mode, cfg["daily_max"])
    with open(report_path, "w", encoding="utf-8") as f:
        f.write(report_text)

    print(report_text)
    print(f"[SAVED] Report : {os.path.abspath(report_path)}")
    print(f"[SAVED] CSV    : {os.path.abspath(csv_path)}")


if __name__ == "__main__":
    main()
